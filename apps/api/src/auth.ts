import { createHash, createHmac, createPublicKey, createVerify, randomBytes, timingSafeEqual } from 'node:crypto'
import type { DocRole, RequestContext } from '@genoffice/host-contract'
import type { AuthSettings, OidcSettings } from './config.js'
import { forbidden, unauthorized } from './errors.js'

export const SESSION_COOKIE = 'genoffice_session'
export const CSRF_COOKIE = 'genoffice_csrf'
export const CSRF_HEADER = 'x-genoffice-csrf'
export const STATE_COOKIE = 'genoffice_oidc_state'
export const TENANT_HEADER = 'x-genoffice-tenant'
export const USER_HEADER = 'x-genoffice-user'

export type Headers = Record<string, string | string[] | undefined>

export interface AuthMetadata {
  mode: 'dev' | 'oidc'
  issuer: string | null
  audience: string | null
  loginUrl: string | null
}

export interface AuthResolution {
  context: RequestContext | null
  via: 'dev' | 'header' | 'cookie' | null
}

export interface SessionResult {
  context: RequestContext
  csrfToken: string
  cookies: string[]
}

export interface LoginRedirect {
  redirectUrl: string
  cookies: string[]
}

export interface AuthService {
  metadata(): AuthMetadata
  resolve(headers: Headers): Promise<AuthResolution>
  /** double-submit check, only for cookie-authenticated writes */
  verifyCsrf(headers: Headers): void
  createSession(token: string): Promise<SessionResult>
  clearSession(): { cookies: string[] }
  beginLogin?(returnTo: string | null): Promise<LoginRedirect>
  completeLogin?(input: {
    code: string
    state: string
    stateCookie: string | null
  }): Promise<{ returnTo: string; session: SessionResult }>
}

export function headerValue(headers: Headers, name: string): string | null {
  const raw = headers[name] ?? headers[name.toLowerCase()]
  if (Array.isArray(raw)) return raw[0] ?? null
  return typeof raw === 'string' ? raw : null
}

/** `Cookie` parsing shared by the auth layer and the CSRF check. */
export function readCookie(headers: Headers, name: string): string | null {
  const raw = headerValue(headers, 'cookie')
  if (!raw) return null
  for (const part of raw.split(';')) {
    const index = part.indexOf('=')
    if (index < 0) continue
    if (part.slice(0, index).trim() !== name) continue
    const value = part.slice(index + 1).trim()
    try {
      return decodeURIComponent(value)
    } catch {
      return value
    }
  }
  return null
}

export function serializeCookie(
  name: string,
  value: string,
  options: { maxAge?: number; httpOnly?: boolean; secure?: boolean; path?: string; sameSite?: string } = {},
): string {
  const parts = [`${name}=${encodeURIComponent(value)}`, `Path=${options.path ?? '/'}`]
  if (options.maxAge !== undefined) parts.push(`Max-Age=${Math.floor(options.maxAge)}`)
  if (options.httpOnly) parts.push('HttpOnly')
  if (options.secure) parts.push('Secure')
  parts.push(`SameSite=${options.sameSite ?? 'Lax'}`)
  return parts.join('; ')
}

export function requestContext(tenantId: string, userId: string, roles: DocRole[], requestId: string): RequestContext {
  return { tenantId, userId, roles, requestId }
}

/**
 * Dev auth trusts two headers so `AUTH_MODE=dev` needs no identity provider.
 * It is meant for local runs and demos; OIDC mode is the production path.
 */
export class DevAuthService implements AuthService {
  constructor(private readonly settings: AuthSettings) {}

  metadata(): AuthMetadata {
    return { mode: 'dev', issuer: null, audience: null, loginUrl: null }
  }

  async resolve(headers: Headers): Promise<AuthResolution> {
    const tenantId = headerValue(headers, TENANT_HEADER)?.trim() || this.settings.devTenant
    const userId = headerValue(headers, USER_HEADER)?.trim() || this.settings.devUser
    return {
      context: requestContext(tenantId, userId, ['owner'], `dev-${tenantId}-${userId}`),
      via: 'dev',
    }
  }

  verifyCsrf(): void {}

  async createSession(token: string): Promise<SessionResult> {
    const tenantId = this.settings.devTenant
    const userId = token.trim() || this.settings.devUser
    return {
      context: requestContext(tenantId, userId, ['owner'], `dev-${tenantId}-${userId}`),
      csrfToken: 'dev',
      cookies: [],
    }
  }

  clearSession(): { cookies: string[] } {
    return { cookies: [] }
  }
}

interface Jwk {
  kid?: string
  kty: string
  alg?: string
  n?: string
  e?: string
  x?: string
  y?: string
  crv?: string
}

interface JwtClaims {
  [key: string]: unknown
  iss?: string
  aud?: string | string[]
  exp?: number
  nbf?: number
  sub?: string
}

export class TokenError extends Error {}

/** Minimal JWS verification: RS256/ES256 against JWKS, HS256 against a shared secret. */
export function verifyJwt(
  token: string,
  options: { secret?: string; jwks?: Jwk[]; issuer?: string | null; audience?: string | null },
): JwtClaims {
  const parts = token.split('.')
  if (parts.length !== 3) throw new TokenError('token is not a JWS')
  const [rawHeader, rawPayload, rawSignature] = parts as [string, string, string]
  const header = JSON.parse(Buffer.from(rawHeader, 'base64url').toString('utf8')) as {
    alg?: string
    kid?: string
  }
  const claims = JSON.parse(Buffer.from(rawPayload, 'base64url').toString('utf8')) as JwtClaims
  const signingInput = `${rawHeader}.${rawPayload}`
  const signature = Buffer.from(rawSignature, 'base64url')

  if (header.alg === 'HS256') {
    if (!options.secret) throw new TokenError('no secret configured')
    const expected = createHmac('sha256', options.secret).update(signingInput).digest()
    if (expected.length !== signature.length || !timingSafeEqual(expected, signature)) {
      throw new TokenError('signature mismatch')
    }
  } else {
    const jwks = options.jwks ?? []
    const jwk = header.kid ? jwks.find((entry) => entry.kid === header.kid) : jwks[0]
    if (!jwk) throw new TokenError('unknown signing key')
    const key = createPublicKey({ key: jwk as never, format: 'jwk' })
    const verifier = createVerify(header.alg === 'ES256' ? 'sha256' : header.alg === 'RS512' ? 'RSA-SHA512' : 'RSA-SHA256')
    verifier.update(signingInput)
    if (!verifier.verify(header.alg === 'ES256' ? { key, dsaEncoding: 'ieee-p1363' } : key, signature)) {
      throw new TokenError('signature mismatch')
    }
  }

  const now = Math.floor(Date.now() / 1000)
  if (typeof claims.exp === 'number' && claims.exp + 30 < now) throw new TokenError('token expired')
  if (typeof claims.nbf === 'number' && claims.nbf - 30 > now) throw new TokenError('token not yet valid')
  if (options.issuer && claims.iss && claims.iss !== options.issuer) throw new TokenError('issuer mismatch')
  if (options.audience) {
    const audiences = Array.isArray(claims.aud) ? claims.aud : claims.aud ? [claims.aud] : []
    if (audiences.length > 0 && !audiences.includes(options.audience)) {
      throw new TokenError('audience mismatch')
    }
  }
  return claims
}

export function signJwt(payload: Record<string, unknown>, secret: string, expiresInSeconds: number): string {
  const header = Buffer.from(JSON.stringify({ alg: 'HS256', typ: 'JWT' })).toString('base64url')
  const body = Buffer.from(
    JSON.stringify({ ...payload, exp: Math.floor(Date.now() / 1000) + expiresInSeconds }),
  ).toString('base64url')
  const signature = createHmac('sha256', secret).update(`${header}.${body}`).digest('base64url')
  return `${header}.${body}.${signature}`
}

export function sanitizeReturnTo(value: unknown): string {
  if (typeof value !== 'string' || !value) return '/'
  if (!value.startsWith('/') || value.startsWith('//') || value.includes('\\')) return '/'
  return value.slice(0, 512)
}

function claimsContext(claims: JwtClaims, requestId: string): RequestContext {
  const tenant =
    stringClaim(claims, ['tenant_id', 'tenantId', 'tid', 'org_id', 'org']) ?? 'default'
  const user =
    stringClaim(claims, ['email', 'preferred_username', 'upn']) ?? claims.sub ?? 'unknown'
  const roles = Array.isArray(claims.roles) ? (claims.roles as DocRole[]) : (['owner'] as DocRole[])
  return requestContext(tenant, user, roles, requestId)
}

function stringClaim(claims: JwtClaims, names: string[]): string | null {
  for (const name of names) {
    const value = claims[name]
    if (typeof value === 'string' && value.trim()) return value.trim()
  }
  return null
}

interface Discovery {
  authorization_endpoint: string
  token_endpoint: string
  jwks_uri: string
  userinfo_endpoint?: string
}

/** Authorization-code + PKCE back-channel: the browser never sees a token. */
export class OidcAuthService implements AuthService {
  private discovery: Discovery | null = null
  private jwks: Jwk[] = []
  private jwksFetchedAt = 0

  constructor(
    private readonly settings: AuthSettings,
    private readonly fetchImpl: typeof fetch = globalThis.fetch,
  ) {
    if (!settings.oidc) throw new Error('OIDC settings are missing')
  }

  private get oidc(): OidcSettings {
    return this.settings.oidc as OidcSettings
  }

  metadata(): AuthMetadata {
    return {
      mode: 'oidc',
      issuer: this.oidc.issuer,
      audience: this.oidc.audience,
      loginUrl: '/api/auth/oidc/authorize',
    }
  }

  async resolve(headers: Headers): Promise<AuthResolution> {
    const authorization = headerValue(headers, 'authorization')
    if (authorization?.toLowerCase().startsWith('bearer ')) {
      const token = authorization.slice(7).trim()
      try {
        const claims = await this.verifyAccessToken(token)
        return { context: claimsContext(claims, `bearer-${claims.sub ?? 'anon'}`), via: 'header' }
      } catch {
        return { context: null, via: null }
      }
    }
    const session = readCookie(headers, SESSION_COOKIE)
    if (!session) return { context: null, via: null }
    try {
      const claims = verifyJwt(session, { secret: this.settings.sessionSecret })
      return { context: claimsContext(claims, `session-${claims.sub ?? 'anon'}`), via: 'cookie' }
    } catch {
      return { context: null, via: null }
    }
  }

  verifyCsrf(headers: Headers): void {
    const cookie = readCookie(headers, CSRF_COOKIE)
    const header = headerValue(headers, CSRF_HEADER)
    if (!cookie || !header || cookie !== header) {
      throw forbidden('csrf token is missing or does not match')
    }
  }

  async createSession(token: string): Promise<SessionResult> {
    let claims: JwtClaims
    try {
      claims = await this.verifyAccessToken(token)
    } catch {
      throw unauthorized('token is not valid')
    }
    return this.issueSession(claimsContext(claims, `exchange-${claims.sub ?? 'anon'}`))
  }

  clearSession(): { cookies: string[] } {
    return {
      cookies: [
        serializeCookie(SESSION_COOKIE, '', { maxAge: 0, httpOnly: true, secure: this.secure() }),
        serializeCookie(CSRF_COOKIE, '', { maxAge: 0, secure: this.secure() }),
      ],
    }
  }

  async beginLogin(returnTo: string | null): Promise<LoginRedirect> {
    const discovery = await this.getDiscovery()
    const state = randomBytes(16).toString('base64url')
    const verifier = randomBytes(32).toString('base64url')
    const challenge = createHash('sha256').update(verifier).digest('base64url')
    const cookie = signJwt(
      { state, verifier, returnTo: sanitizeReturnTo(returnTo) },
      this.settings.sessionSecret,
      600,
    )
    const url = new URL(discovery.authorization_endpoint)
    url.searchParams.set('response_type', 'code')
    url.searchParams.set('client_id', this.oidc.clientId)
    url.searchParams.set('redirect_uri', this.oidc.redirectUri)
    url.searchParams.set('scope', this.oidc.scopes)
    url.searchParams.set('state', state)
    url.searchParams.set('code_challenge', challenge)
    url.searchParams.set('code_challenge_method', 'S256')
    return {
      redirectUrl: url.toString(),
      cookies: [serializeCookie(STATE_COOKIE, cookie, { maxAge: 600, httpOnly: true, secure: this.secure() })],
    }
  }

  async completeLogin(input: {
    code: string
    state: string
    stateCookie: string | null
  }): Promise<{ returnTo: string; session: SessionResult }> {
    if (!input.stateCookie) throw unauthorized('login state is missing')
    let payload: { state?: string; verifier?: string; returnTo?: string }
    try {
      payload = verifyJwt(input.stateCookie, { secret: this.settings.sessionSecret }) as unknown as {
        state?: string
        verifier?: string
        returnTo?: string
      }
    } catch {
      throw unauthorized('login state is not valid')
    }
    if (!payload.state || payload.state !== input.state || !payload.verifier) {
      throw unauthorized('login state does not match')
    }
    const discovery = await this.getDiscovery()
    const form = new URLSearchParams({
      grant_type: 'authorization_code',
      code: input.code,
      redirect_uri: this.oidc.redirectUri,
      client_id: this.oidc.clientId,
      code_verifier: payload.verifier,
    })
    const response = await this.fetchImpl(discovery.token_endpoint, {
      method: 'POST',
      headers: {
        'content-type': 'application/x-www-form-urlencoded',
        authorization: `Basic ${Buffer.from(`${this.oidc.clientId}:${this.oidc.clientSecret}`).toString('base64')}`,
      },
      body: form.toString(),
    })
    if (!response.ok) throw unauthorized('token exchange failed')
    const body = (await response.json()) as { access_token?: string; id_token?: string }
    const idToken = body.id_token ?? body.access_token
    if (!idToken) throw unauthorized('token exchange returned no token')
    let claims: JwtClaims
    try {
      claims = await this.verifyIdToken(idToken)
    } catch {
      throw unauthorized('id token is not valid')
    }
    const context = claimsContext(claims, `login-${claims.sub ?? 'anon'}`)
    return { returnTo: sanitizeReturnTo(payload.returnTo), session: this.issueSession(context) }
  }

  private issueSession(context: RequestContext): SessionResult {
    const token = signJwt(
      { sub: context.userId, tenant_id: context.tenantId, roles: context.roles, email: context.userId },
      this.settings.sessionSecret,
      60 * 60 * 8,
    )
    const csrfToken = randomBytes(18).toString('base64url')
    return {
      context,
      csrfToken,
      cookies: [
        serializeCookie(SESSION_COOKIE, token, { maxAge: 60 * 60 * 8, httpOnly: true, secure: this.secure() }),
        serializeCookie(CSRF_COOKIE, csrfToken, { maxAge: 60 * 60 * 8, secure: this.secure() }),
      ],
    }
  }

  private secure(): boolean {
    return this.oidc.redirectUri.startsWith('https://')
  }

  private async verifyAccessToken(token: string): Promise<JwtClaims> {
    const discovery = await this.getDiscovery()
    const jwks = await this.getJwks(discovery.jwks_uri)
    return verifyJwt(token, {
      jwks,
      issuer: this.oidc.issuer,
      audience: this.oidc.audience,
    })
  }

  private async verifyIdToken(token: string): Promise<JwtClaims> {
    const discovery = await this.getDiscovery()
    const jwks = await this.getJwks(discovery.jwks_uri)
    return verifyJwt(token, { jwks, issuer: this.oidc.issuer })
  }

  private async getDiscovery(): Promise<Discovery> {
    if (this.discovery) return this.discovery
    const issuer = this.oidc.issuer.replace(/\/+$/, '')
    const response = await this.fetchImpl(`${issuer}/.well-known/openid-configuration`)
    if (!response.ok) throw new Error('OIDC discovery failed')
    const body = (await response.json()) as Partial<Discovery>
    const authorizationEndpoint = this.oidc.authorizationEndpoint ?? body.authorization_endpoint
    const tokenEndpoint = this.oidc.tokenEndpoint ?? body.token_endpoint
    const jwksUri = body.jwks_uri
    if (!authorizationEndpoint || !tokenEndpoint || !jwksUri) {
      throw new Error('OIDC discovery is missing endpoints')
    }
    this.discovery = {
      authorization_endpoint: authorizationEndpoint,
      token_endpoint: tokenEndpoint,
      jwks_uri: jwksUri,
      userinfo_endpoint: this.oidc.userinfoEndpoint ?? body.userinfo_endpoint,
    }
    return this.discovery
  }

  private async getJwks(uri: string): Promise<Jwk[]> {
    const stale = Date.now() - this.jwksFetchedAt > 5 * 60_000
    if (this.jwks.length > 0 && !stale) return this.jwks
    const response = await this.fetchImpl(uri)
    if (!response.ok) throw new Error('JWKS fetch failed')
    const body = (await response.json()) as { keys?: Jwk[] }
    this.jwks = body.keys ?? []
    this.jwksFetchedAt = Date.now()
    return this.jwks
  }
}

export function createAuthService(settings: AuthSettings, fetchImpl?: typeof fetch): AuthService {
  if (settings.mode === 'oidc') {
    if (!settings.oidc) throw new Error('AUTH_MODE=oidc requires OIDC settings')
    return new OidcAuthService(settings, fetchImpl)
  }
  return new DevAuthService(settings)
}

export function createOidcAuthService(settings: AuthSettings, fetchImpl?: typeof fetch): OidcAuthService {
  return new OidcAuthService(settings, fetchImpl)
}
