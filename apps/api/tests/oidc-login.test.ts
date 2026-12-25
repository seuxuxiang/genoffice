import { createHash } from 'node:crypto'
import { mkdtempSync, rmSync } from 'node:fs'
import type { Server } from 'node:http'
import type { AddressInfo } from 'node:net'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { createLocalJWKSet, exportJWK, generateKeyPair, SignJWT } from 'jose'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { LocalBlobStore } from '../src/blob-store'
import { loadConfig, type AuthSettings } from '../src/config'
import { createOidcAuthService } from '../src/auth'
import { createApiServer } from '../src/http/server'
import { SqliteDocumentStore } from '../src/store'

const ISSUER = 'https://idp.test'
const AUDIENCE = 'genoffice'
const CLIENT_ID = 'genoffice-web'

let dir: string
let store: SqliteDocumentStore
let server: Server
let baseUrl: string
let privateKey: Awaited<ReturnType<typeof generateKeyPair>>['privateKey']
let tokenCalls: URLSearchParams[]
let discoveryCalls: string[]
let idToken: string
let tokenStatus: number

interface LoginSettings {
  redirectUri?: string
  endpoints?: boolean
  clientId?: string
}

function settings(options: LoginSettings = {}): AuthSettings {
  return {
    mode: 'oidc',
    issuer: ISSUER,
    audience: AUDIENCE,
    tenantClaim: 'tenant_id',
    rolesClaim: 'roles',
    sessionSecret: 's'.repeat(32),
    sessionTtlSeconds: 3600,
    secureCookies: false,
    clientId: options.clientId ?? CLIENT_ID,
    redirectUri: options.redirectUri,
    scopes: ['openid', 'profile', 'email'],
    ...(options.endpoints === false
      ? {}
      : {
          authorizationEndpoint: `${ISSUER}/authorize`,
          tokenEndpoint: `${ISSUER}/token`,
        }),
  }
}

/** Fake IdP: serves discovery and validates the PKCE verifier like a real one. */
function idpFetch(challengeOf: () => string | null): typeof fetch {
  return (async (input: string | URL | Request, init?: RequestInit) => {
    const url = String(input)
    if (url.endsWith('/.well-known/openid-configuration')) {
      discoveryCalls.push(url)
      return new Response(
        JSON.stringify({
          authorization_endpoint: `${ISSUER}/authorize`,
          token_endpoint: `${ISSUER}/token`,
        }),
        { headers: { 'content-type': 'application/json' } },
      )
    }
    if (url === `${ISSUER}/token`) {
      const form = new URLSearchParams(String(init?.body))
      tokenCalls.push(form)
      if (tokenStatus !== 200) {
        return new Response(JSON.stringify({ error: 'invalid_grant' }), { status: tokenStatus })
      }
      const verifier = form.get('code_verifier') ?? ''
      const computed = createHash('sha256').update(verifier).digest('base64url')
      if (computed !== challengeOf()) {
        return new Response(JSON.stringify({ error: 'invalid_grant' }), { status: 400 })
      }
      return new Response(JSON.stringify({ id_token: idToken }), {
        headers: { 'content-type': 'application/json' },
      })
    }
    return new Response('not found', { status: 404 })
  }) as typeof fetch
}

let currentChallenge: string | null = null

beforeEach(async () => {
  dir = mkdtempSync(join(tmpdir(), 'genoffice-oidc-'))
  tokenCalls = []
  discoveryCalls = []
  tokenStatus = 200
  currentChallenge = null

  const config = loadConfig({ GENOFFICE_DATA_DIR: dir })
  const blobs = new LocalBlobStore(join(dir, 'blobs'))
  store = new SqliteDocumentStore(join(dir, 'genoffice.sqlite'), blobs)
  await store.migrate()

  const pair = await generateKeyPair('RS256')
  privateKey = pair.privateKey
  const jwk = { ...(await exportJWK(pair.publicKey)), kid: 'test', alg: 'RS256', use: 'sig' }
  idToken = await new SignJWT({ tenant_id: 't1', roles: ['editor'] })
    .setProtectedHeader({ alg: 'RS256', kid: 'test' })
    .setSubject('alice@example.com')
    .setIssuer(ISSUER)
    .setAudience(AUDIENCE)
    .setIssuedAt()
    .setExpirationTime('5m')
    .sign(privateKey)

  const auth = createOidcAuthService(
    settings(),
    store,
    createLocalJWKSet({ keys: [jwk] }),
    idpFetch(() => currentChallenge),
  )
  server = createApiServer({ config, store, blobs, auth })
  await new Promise<void>((resolve) => server.listen(0, '127.0.0.1', resolve))
  const address = server.address() as AddressInfo
  baseUrl = `http://127.0.0.1:${address.port}`
})

afterEach(async () => {
  server.closeAllConnections?.()
  await new Promise<void>((resolve) => server.close(() => resolve()))
  await store.close()
  rmSync(dir, { recursive: true, force: true })
})

function cookieFrom(response: Response, name: string): string | null {
  for (const value of response.headers.getSetCookie()) {
    const pair = value.split(';')[0]
    if (pair.startsWith(`${name}=`)) return pair
  }
  return null
}

function cookieValue(cookie: string): string {
  return cookie.slice(cookie.indexOf('=') + 1)
}

async function startLogin(returnTo = '/web.html?doc=abc'): Promise<{
  location: URL
  state: string
  stateCookie: string
  stateSetCookie: string
}> {
  const response = await fetch(
    `${baseUrl}/api/auth/oidc/authorize?returnTo=${encodeURIComponent(returnTo)}`,
    { redirect: 'manual' },
  )
  expect(response.status).toBe(302)
  const location = new URL(response.headers.get('location') ?? '')
  const state = location.searchParams.get('state') ?? ''
  const stateSetCookie = response.headers
    .getSetCookie()
    .find((value) => value.startsWith('genoffice_oidc_state='))
  expect(stateSetCookie).toBeTruthy()
  const stateCookie = cookieFrom(response, 'genoffice_oidc_state')
  expect(stateCookie).toBeTruthy()
  currentChallenge = location.searchParams.get('code_challenge')
  return { location, state, stateCookie: stateCookie!, stateSetCookie: stateSetCookie! }
}

describe('OIDC browser login (BFF + PKCE)', () => {
  it('redirects to the IdP with an S256 challenge and state', async () => {
    const { location, state, stateSetCookie } = await startLogin()

    expect(location.origin + location.pathname).toBe(`${ISSUER}/authorize`)
    expect(location.searchParams.get('response_type')).toBe('code')
    expect(location.searchParams.get('client_id')).toBe(CLIENT_ID)
    expect(location.searchParams.get('redirect_uri')).toBe(`${baseUrl}/api/auth/callback`)
    expect(location.searchParams.get('scope')).toBe('openid profile email')
    expect(location.searchParams.get('code_challenge_method')).toBe('S256')
    expect(location.searchParams.get('code_challenge')).toMatch(/^[A-Za-z0-9_-]{43}$/)
    expect(location.searchParams.get('state')).toBe(state)
    expect(stateSetCookie).toContain('HttpOnly')
    expect(stateSetCookie).toContain('SameSite=Lax')
  })

  it('completes the exchange, verifies PKCE and sets the session', async () => {
    const { location, state, stateCookie } = await startLogin()

    const callback = await fetch(
      `${baseUrl}/api/auth/callback?code=auth-code&state=${encodeURIComponent(state)}`,
      { headers: { cookie: stateCookie }, redirect: 'manual' },
    )
    expect(callback.status).toBe(302)
    expect(callback.headers.get('location')).toBe('/web.html?doc=abc')

    const form = tokenCalls[0]
    expect(form.get('grant_type')).toBe('authorization_code')
    expect(form.get('code')).toBe('auth-code')
    expect(form.get('client_id')).toBe(CLIENT_ID)
    expect(form.get('redirect_uri')).toBe(`${baseUrl}/api/auth/callback`)
    expect(form.get('code_verifier')).toBeTruthy()

    const sessionCookies = callback.headers
      .getSetCookie()
      .map((value) => value.split(';')[0])
      .join('; ')
    expect(sessionCookies).toContain('genoffice_session=')
    expect(sessionCookies).toContain('genoffice_csrf=')

    const me = await fetch(`${baseUrl}/api/me`, { headers: { cookie: sessionCookies } })
    expect(me.status).toBe(200)
    expect(await me.json()).toMatchObject({
      tenantId: 't1',
      userId: 'alice@example.com',
      roles: ['editor'],
    })

    // the state cookie is cleared so a replayed callback cannot reuse it
    const cleared = cookieFrom(callback, 'genoffice_oidc_state')
    expect(cleared).toBe('genoffice_oidc_state=')
    expect(callback.headers.get('location')).not.toContain('//evil')
    expect(location.searchParams.get('code_challenge')).toBeTruthy()
  })

  it('falls back to the return path when redirect_to tries to leave the site', async () => {
    const { state, stateCookie } = await startLogin('//evil.example/steal')

    const callback = await fetch(
      `${baseUrl}/api/auth/callback?code=auth-code&state=${encodeURIComponent(state)}`,
      { headers: { cookie: stateCookie }, redirect: 'manual' },
    )
    expect(callback.status).toBe(302)
    expect(callback.headers.get('location')).toBe('/web.html')
  })

  it('rejects a callback whose state does not match the cookie', async () => {
    const { stateCookie } = await startLogin()
    const response = await fetch(
      `${baseUrl}/api/auth/callback?code=auth-code&state=other-state`,
      { headers: { cookie: stateCookie }, redirect: 'manual' },
    )
    expect(response.status).toBe(403)
    expect(tokenCalls).toHaveLength(0)
  })

  it('requires the state cookie', async () => {
    const { state } = await startLogin()
    const response = await fetch(
      `${baseUrl}/api/auth/callback?code=auth-code&state=${encodeURIComponent(state)}`,
      { redirect: 'manual' },
    )
    expect(response.status).toBe(400)
    expect(tokenCalls).toHaveLength(0)
  })

  it('reports an IdP-side refusal', async () => {
    const { stateCookie } = await startLogin()
    const response = await fetch(
      `${baseUrl}/api/auth/callback?error=access_denied&state=whatever`,
      { headers: { cookie: stateCookie }, redirect: 'manual' },
    )
    expect(response.status).toBe(401)
    expect(tokenCalls).toHaveLength(0)
  })

  it('maps a failed token exchange to 401', async () => {
    const { state, stateCookie } = await startLogin()
    tokenStatus = 400
    const response = await fetch(
      `${baseUrl}/api/auth/callback?code=auth-code&state=${encodeURIComponent(state)}`,
      { headers: { cookie: stateCookie }, redirect: 'manual' },
    )
    expect(response.status).toBe(401)
  })

  it('discovers the IdP endpoints when they are not configured', async () => {
    const config = loadConfig({ GENOFFICE_DATA_DIR: dir })
    const blobs = new LocalBlobStore(join(dir, 'blobs-2'))
    const discovered = new SqliteDocumentStore(join(dir, 'discovered.sqlite'), blobs)
    await discovered.migrate()
    const pair = await generateKeyPair('RS256')
    const jwk = { ...(await exportJWK(pair.publicKey)), kid: 'test', alg: 'RS256', use: 'sig' }
    const auth = createOidcAuthService(
      settings({ endpoints: false }),
      discovered,
      createLocalJWKSet({ keys: [jwk] }),
      idpFetch(() => currentChallenge),
    )
    const other = createApiServer({ config, store: discovered, blobs, auth })
    await new Promise<void>((resolve) => other.listen(0, '127.0.0.1', resolve))
    const port = (other.address() as AddressInfo).port
    try {
      const response = await fetch(`http://127.0.0.1:${port}/api/auth/oidc/authorize`, {
        redirect: 'manual',
      })
      expect(response.status).toBe(302)
      expect(discoveryCalls).toEqual([`${ISSUER}/.well-known/openid-configuration`])
      expect(response.headers.get('location')).toContain(`${ISSUER}/authorize?`)
    } finally {
      other.closeAllConnections?.()
      await new Promise<void>((resolve) => other.close(() => resolve()))
      await discovered.close()
    }
  })

  it('advertises the login URL to the SPA only when a client is configured', async () => {
    const response = await fetch(`${baseUrl}/api/auth/config`)
    expect(await response.json()).toEqual({
      mode: 'oidc',
      issuer: ISSUER,
      audience: AUDIENCE,
      loginUrl: '/api/auth/oidc/authorize',
    })
  })
})
