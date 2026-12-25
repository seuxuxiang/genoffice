import { generateKeyPairSync, sign as nodeSign, type KeyObject } from 'node:crypto'
import { describe, expect, it } from 'vitest'
import { OidcAuthService, readCookie, STATE_COOKIE } from '../src/auth.js'
import type { AuthSettings } from '../src/config.js'

const { privateKey, publicKey } = generateKeyPairSync('rsa', { modulusLength: 2048 })
const publicJwk = { ...(publicKey.export({ format: 'jwk' }) as Record<string, unknown>), kid: 'kid-1', alg: 'RS256', use: 'sig' }

const settings: AuthSettings = {
  mode: 'oidc',
  sessionSecret: 'oidc-test-session-secret',
  devTenant: 'demo',
  devUser: 'demo@localhost',
  oidc: {
    issuer: 'https://id.example.com',
    audience: 'genoffice',
    clientId: 'client-1',
    clientSecret: 'secret-1',
    redirectUri: 'https://docs.example.com/api/auth/callback',
    scopes: 'openid profile email',
    authorizationEndpoint: null,
    tokenEndpoint: null,
    userinfoEndpoint: null,
  },
}

function json(body: unknown): Response {
  return new Response(JSON.stringify(body), {
    status: 200,
    headers: { 'content-type': 'application/json' },
  })
}

function signRs256(claims: Record<string, unknown>, key: KeyObject = privateKey): string {
  const header = Buffer.from(JSON.stringify({ alg: 'RS256', kid: 'kid-1', typ: 'JWT' })).toString('base64url')
  const payload = Buffer.from(
    JSON.stringify({ exp: Math.floor(Date.now() / 1000) + 600, ...claims }),
  ).toString('base64url')
  const signature = nodeSign('RSA-SHA256', Buffer.from(`${header}.${payload}`), key).toString('base64url')
  return `${header}.${payload}.${signature}`
}

const idClaims = {
  iss: 'https://id.example.com',
  aud: 'client-1',
  sub: 'user-9',
  email: 'u9@acme.test',
  tenant_id: 'acme',
}

function makeService(options: { verifierSeen?: string[] } = {}): OidcAuthService {
  const fetchImpl: typeof fetch = async (input, init) => {
    const url = String(input)
    if (url.endsWith('/.well-known/openid-configuration')) {
      return json({
        authorization_endpoint: 'https://id.example.com/authorize',
        token_endpoint: 'https://id.example.com/token',
        jwks_uri: 'https://id.example.com/jwks',
      })
    }
    if (url.endsWith('/jwks')) return json({ keys: [publicJwk] })
    if (url === 'https://id.example.com/token') {
      const form = new URLSearchParams(String(init?.body ?? ''))
      if (!form.get('code_verifier')) return new Response('missing verifier', { status: 400 })
      options.verifierSeen?.push(String(form.get('code_verifier')))
      return json({ id_token: signRs256(idClaims) })
    }
    return new Response('not found', { status: 404 })
  }
  return new OidcAuthService(settings, fetchImpl)
}

function cookieValue(cookies: string[], name: string): string | null {
  for (const cookie of cookies) {
    const head = cookie.split(';')[0] ?? ''
    const index = head.indexOf('=')
    if (index > 0 && head.slice(0, index) === name) return head.slice(index + 1)
  }
  return null
}

describe('OIDC authorization code + PKCE', () => {
  it('redirects with PKCE and a signed state cookie', async () => {
    const service = makeService()
    const login = await service.beginLogin('/doc/123')
    const url = new URL(login.redirectUrl)
    expect(url.origin).toBe('https://id.example.com')
    expect(url.searchParams.get('response_type')).toBe('code')
    expect(url.searchParams.get('client_id')).toBe('client-1')
    expect(url.searchParams.get('code_challenge_method')).toBe('S256')
    expect(url.searchParams.get('code_challenge')).toBeTruthy()
    expect(url.searchParams.get('state')).toBeTruthy()

    const stateCookie = cookieValue(login.cookies, STATE_COOKIE)
    expect(stateCookie).toBeTruthy()
    expect(login.cookies[0]).toContain('HttpOnly')
  })

  it('exchanges the code and issues session + csrf cookies', async () => {
    const verifiers: string[] = []
    const service = makeService({ verifierSeen: verifiers })
    const login = await service.beginLogin('/doc/123')
    const state = new URL(login.redirectUrl).searchParams.get('state') as string
    const stateCookie = cookieValue(login.cookies, STATE_COOKIE) as string

    const result = await service.completeLogin({ code: 'auth-code', state, stateCookie })
    expect(result.returnTo).toBe('/doc/123')
    expect(verifiers).toHaveLength(1)
    expect(result.session.context).toMatchObject({ tenantId: 'acme', userId: 'u9@acme.test' })

    const session = cookieValue(result.session.cookies, 'genoffice_session') as string
    const csrf = cookieValue(result.session.cookies, 'genoffice_csrf') as string
    expect(session).toBeTruthy()
    expect(csrf).toBe(result.session.csrfToken)

    const resolution = await service.resolve({ cookie: `genoffice_session=${session}` })
    expect(resolution.via).toBe('cookie')
    expect(resolution.context).toMatchObject({ tenantId: 'acme', userId: 'u9@acme.test' })
    expect(readCookie({ cookie: `genoffice_csrf=${csrf}` }, 'genoffice_csrf')).toBe(csrf)
  })

  it('rejects a state that does not match the cookie', async () => {
    const service = makeService()
    const login = await service.beginLogin('/')
    const stateCookie = cookieValue(login.cookies, STATE_COOKIE) as string
    await expect(
      service.completeLogin({ code: 'auth-code', state: 'forged', stateCookie }),
    ).rejects.toMatchObject({ code: 'unauthorized' })
  })

  it('rejects a callback without the state cookie', async () => {
    const service = makeService()
    await expect(
      service.completeLogin({ code: 'auth-code', state: 'anything', stateCookie: null }),
    ).rejects.toMatchObject({ code: 'unauthorized' })
  })

  it('rejects an id token signed by another key', async () => {
    const other = generateKeyPairSync('rsa', { modulusLength: 2048 })
    const service = makeService()
    const login = await service.beginLogin('/')
    const state = new URL(login.redirectUrl).searchParams.get('state') as string
    const stateCookie = cookieValue(login.cookies, STATE_COOKIE) as string
    const forged = signRs256(idClaims, other.privateKey)
    const forgedService = new OidcAuthService(settings, async (input) => {
      const url = String(input)
      if (url.endsWith('/.well-known/openid-configuration')) {
        return json({
          authorization_endpoint: 'https://id.example.com/authorize',
          token_endpoint: 'https://id.example.com/token',
          jwks_uri: 'https://id.example.com/jwks',
        })
      }
      if (url.endsWith('/jwks')) return json({ keys: [publicJwk] })
      return json({ id_token: forged })
    })
    await expect(
      forgedService.completeLogin({ code: 'auth-code', state, stateCookie }),
    ).rejects.toMatchObject({ code: 'unauthorized' })
    expect(service.metadata().loginUrl).toBe('/api/auth/oidc/authorize')
  })
})
