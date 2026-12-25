import { mkdtempSync, rmSync } from 'node:fs'
import type { Server } from 'node:http'
import type { AddressInfo } from 'node:net'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { exportJWK, generateKeyPair, SignJWT, createLocalJWKSet } from 'jose'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { LocalBlobStore } from '../src/blob-store'
import { loadConfig, type AuthSettings } from '../src/config'
import { createOidcAuthService } from '../src/auth'
import { createApiServer } from '../src/http/server'
import { SqliteDocumentStore } from '../src/store'

const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'

let dir: string
let store: SqliteDocumentStore
let server: Server
let baseUrl: string
let token: string
let cookieHeader: string
let csrfToken: string

function settings(): AuthSettings {
  return {
    mode: 'oidc',
    issuer: 'https://idp.test',
    audience: 'genoffice',
    tenantClaim: 'tenant_id',
    rolesClaim: 'roles',
    sessionSecret: 's'.repeat(32),
    sessionTtlSeconds: 3600,
    secureCookies: false,
    scopes: ['openid'],
  }
}

beforeEach(async () => {
  dir = mkdtempSync(join(tmpdir(), 'genoffice-auth-'))
  const config = loadConfig({ GENOFFICE_DATA_DIR: dir })
  const blobs = new LocalBlobStore(join(dir, 'blobs'))
  store = new SqliteDocumentStore(join(dir, 'genoffice.sqlite'), blobs)
  await store.migrate()

  const { publicKey, privateKey } = await generateKeyPair('RS256')
  const jwk = { ...(await exportJWK(publicKey)), kid: 'test', alg: 'RS256', use: 'sig' }
  const keyResolver = createLocalJWKSet({ keys: [jwk] })
  token = await new SignJWT({ tenant_id: 't1', roles: ['editor'] })
    .setProtectedHeader({ alg: 'RS256', kid: 'test' })
    .setSubject('alice@example.com')
    .setIssuer('https://idp.test')
    .setAudience('genoffice')
    .setIssuedAt()
    .setExpirationTime('5m')
    .sign(privateKey)

  const auth = createOidcAuthService(settings(), store, keyResolver)
  server = createApiServer({ config, store, blobs, auth })
  await new Promise<void>((resolve) => server.listen(0, '127.0.0.1', resolve))
  const address = server.address() as AddressInfo
  baseUrl = `http://127.0.0.1:${address.port}`

  const response = await fetch(`${baseUrl}/api/auth/session`, {
    method: 'POST',
    headers: { 'content-type': 'application/json' },
    body: JSON.stringify({ token }),
  })
  expect(response.status).toBe(200)
  const body = (await response.json()) as { csrfToken: string }
  csrfToken = body.csrfToken
  const setCookies = response.headers.getSetCookie()
  expect(setCookies.length).toBe(2)
  cookieHeader = setCookies.map((value) => value.split(';')[0]).join('; ')
})

afterEach(async () => {
  server.closeAllConnections?.()
  await new Promise<void>((resolve) => server.close(() => resolve()))
  await store.close()
  rmSync(dir, { recursive: true, force: true })
})

describe('OIDC session auth', () => {
  it('exchanges an OIDC token for a session and resolves its tenant', async () => {
    const me = await fetch(`${baseUrl}/api/me`, { headers: { cookie: cookieHeader } })
    expect(me.status).toBe(200)
    expect(await me.json()).toMatchObject({
      tenantId: 't1',
      userId: 'alice@example.com',
      roles: ['editor'],
    })
  })

  it('accepts a bearer token without cookies', async () => {
    const response = await fetch(`${baseUrl}/api/documents`, {
      headers: { authorization: `Bearer ${token}` },
    })
    expect(response.status).toBe(200)
  })

  it('requires CSRF for cookie-authenticated writes', async () => {
    const blocked = await fetch(`${baseUrl}/api/documents?name=a.docx&mime=${encodeURIComponent(DOCX_MIME)}`, {
      method: 'POST',
      headers: { cookie: cookieHeader },
      body: 'hello',
    })
    expect(blocked.status).toBe(403)

    const allowed = await fetch(
      `${baseUrl}/api/documents?name=a.docx&mime=${encodeURIComponent(DOCX_MIME)}`,
      {
        method: 'POST',
        headers: { cookie: cookieHeader, 'x-genoffice-csrf': csrfToken },
        body: 'hello',
      },
    )
    expect(allowed.status).toBe(201)
  })

  it('rejects anonymous requests with a bearer challenge', async () => {
    const response = await fetch(`${baseUrl}/api/documents`)
    expect(response.status).toBe(401)
    expect(response.headers.get('www-authenticate')).toBe('Bearer')
  })

  it('exposes public auth metadata for the SPA', async () => {
    const response = await fetch(`${baseUrl}/api/auth/config`)
    expect(await response.json()).toEqual({
      mode: 'oidc',
      issuer: 'https://idp.test',
      audience: 'genoffice',
      loginUrl: null,
    })
  })
})
