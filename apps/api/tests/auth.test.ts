import { describe, expect, it } from 'vitest'
import {
  CSRF_COOKIE,
  CSRF_HEADER,
  DevAuthService,
  OidcAuthService,
  SESSION_COOKIE,
  sanitizeReturnTo,
  signJwt,
  verifyJwt,
} from '../src/auth.js'
import type { AuthSettings } from '../src/config.js'

const settings: AuthSettings = {
  mode: 'oidc',
  sessionSecret: 'test-session-secret',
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

describe('jwt helpers', () => {
  it('round-trips a payload signed with the session secret', () => {
    const token = signJwt({ sub: 'alice', tenant_id: 't1' }, 'test-session-secret', 60)
    const claims = verifyJwt(token, { secret: 'test-session-secret' })
    expect(claims.sub).toBe('alice')
    expect(claims.tenant_id).toBe('t1')
  })

  it('rejects a token signed with another secret', () => {
    const token = signJwt({ sub: 'alice' }, 'other-secret', 60)
    expect(() => verifyJwt(token, { secret: 'test-session-secret' })).toThrow(/signature/)
  })

  it('rejects an expired token', () => {
    const token = signJwt({ sub: 'alice' }, 'test-session-secret', -120)
    expect(() => verifyJwt(token, { secret: 'test-session-secret' })).toThrow(/expired/)
  })
})

describe('sanitizeReturnTo', () => {
  it('keeps same-origin paths only', () => {
    expect(sanitizeReturnTo('/doc/1')).toBe('/doc/1')
    expect(sanitizeReturnTo('//evil.example.com')).toBe('/')
    expect(sanitizeReturnTo('https://evil.example.com')).toBe('/')
    expect(sanitizeReturnTo('\\\\evil')).toBe('/')
    expect(sanitizeReturnTo(null)).toBe('/')
  })
})

describe('DevAuthService', () => {
  const dev = new DevAuthService({ ...settings, mode: 'dev', oidc: null })

  it('trusts the tenant and user headers', async () => {
    const resolution = await dev.resolve({
      'x-genoffice-tenant': 'acme',
      'x-genoffice-user': 'bob@acme.test',
    })
    expect(resolution.context).toMatchObject({ tenantId: 'acme', userId: 'bob@acme.test' })
    expect(dev.metadata().mode).toBe('dev')
  })

  it('falls back to the configured demo principal', async () => {
    const resolution = await dev.resolve({})
    expect(resolution.context).toMatchObject({ tenantId: 'demo', userId: 'demo@localhost' })
  })
})

describe('OidcAuthService', () => {
  const oidc = new OidcAuthService(settings, async () => new Response('{}', { status: 404 }))

  it('reads the principal out of a valid session cookie', async () => {
    const token = signJwt({ sub: 'carol', tenant_id: 'acme', email: 'carol@acme.test' }, settings.sessionSecret, 600)
    const resolution = await oidc.resolve({ cookie: `${SESSION_COOKIE}=${token}` })
    expect(resolution.via).toBe('cookie')
    expect(resolution.context).toMatchObject({ tenantId: 'acme', userId: 'carol@acme.test' })
  })

  it('ignores a tampered session cookie', async () => {
    const resolution = await oidc.resolve({ cookie: `${SESSION_COOKIE}=not-a-jwt` })
    expect(resolution.context).toBeNull()
  })

  it('requires the double-submit CSRF header for cookie writes', () => {
    expect(() =>
      oidc.verifyCsrf({
        cookie: `${CSRF_COOKIE}=token-1`,
        [CSRF_HEADER]: 'token-2',
      }),
    ).toThrow(/csrf/)
    expect(() =>
      oidc.verifyCsrf({ cookie: `${CSRF_COOKIE}=token-1`, [CSRF_HEADER]: 'token-1' }),
    ).not.toThrow()
  })
})
