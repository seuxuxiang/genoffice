import { createHash, randomBytes, randomUUID } from 'node:crypto'
import type { IncomingMessage } from 'node:http'
import {
  SignJWT,
  createRemoteJWKSet,
  jwtVerify,
  type JWTPayload,
  type JWTVerifyGetKey,
} from 'jose'
import type { DocRole, RequestContext } from '@genoffice/host-contract'
import { ApiError, BadRequestError, ForbiddenError, UnauthorizedError } from './errors.js'
import type { ApiConfig, AuthSettings } from './config.js'
import type { DocumentRepository } from './repository.js'
import { assertSafeId, assertUserId } from './ids.js'

export type AuthMethod = 'dev' | 'bearer' | 'cookie'

export interface AuthResult {
  context: RequestContext
  method: AuthMethod
}

export interface SessionResult {
  result: AuthResult
  /** full Set-Cookie values: session (HttpOnly) + readable CSRF cookie */
  cookies: string[]
  csrfToken: string
}

/** Public view of the active auth mode, served to the SPA on /api/auth/config. */
export interface AuthMetadata {
  mode: 'dev' | 'oidc'
  issuer: string | null
  audience: string | null
  /** where the SPA sends the browser to start the BFF login flow */
  loginUrl: string | null
}

export interface BeginLoginInput {
  /** absolute callback URL registered with the IdP */
  redirectUri: string
  /** same-origin path the browser returns to after login */
  returnTo?: string
}

export interface BeginLoginResult {
  location: string
  cookies: string[]
}

export interface CompleteLoginInput {
  code?: string
  state?: string
  /** signed state cookie set by `beginLogin` */
  stateToken?: string
  error?: string
  redirectUri: string
}

export interface CompleteLoginResult {
  cookies: string[]
  /** same-origin path to continue on after the HTTP redirect */
  redirectTo: string
}

export interface AuthService {
  metadata(): AuthMetadata
  resolve(req: IncomingMessage): Promise<AuthResult>
  createSession(token: string): Promise<SessionResult>
  clearSession(): string[]
  /** cookie-auth writes must echo the CSRF cookie in `x-genoffice-csrf` */
  verifyCsrf(req: IncomingMessage): void
  /** BFF authorization-code + PKCE; absent on the dev auth service */
  beginLogin?(input: BeginLoginInput): Promise<BeginLoginResult>
  completeLogin?(input: CompleteLoginInput): Promise<CompleteLoginResult>
}

const SESSION_COOKIE = 'genoffice_session'
const CSRF_COOKIE = 'genoffice_csrf'
const STATE_COOKIE = 'genoffice_oidc_state'
const SESSION_ISSUER = 'genoffice'
const SESSION_AUDIENCE = 'genoffice-web'
const STATE_ISSUER = 'genoffice-oidc-state'
const STATE_TTL_SECONDS = 10 * 60
const ROLES = new Set<DocRole>(['owner', 'admin', 'editor', 'viewer'])
const ROLE_RANK: Record<DocRole, number> = { viewer: 1, editor: 2, admin: 3, owner: 4 }

function header(req: IncomingMessage, name: string): string | undefined {
  const value = req.headers[name]
  return Array.isArray(value) ? value[0] : value
}

export function parseCookies(value: string | undefined): Record<string, string> {
  const cookies: Record<string, string> = {}
  if (!value) return cookies
  for (const part of value.split(';')) {
    const index = part.indexOf('=')
    if (index < 0) continue
    const key = part.slice(0, index).trim()
    const raw = part.slice(index + 1).trim()
    if (!key) continue
    try {
      cookies[key] = decodeURIComponent(raw)
    } catch {
      cookies[key] = raw
    }
  }
  return cookies
}

function cookie(name: string, value: string, maxAge: number, secure: boolean): string {
  return `${name}=${encodeURIComponent(value)}; Path=/; SameSite=Lax; Max-Age=${maxAge}${
    secure ? '; Secure' : ''
  }`
}

function rolesFromPayload(payload: JWTPayload, claim: string): DocRole[] {
  const raw = payload[claim]
  const values = Array.isArray(raw)
    ? raw
    : typeof raw === 'string'
      ? raw.split(/[\s,]+/)
      : []
  const roles = values.filter(
    (value): value is DocRole => typeof value === 'string' && ROLES.has(value as DocRole),
  )
  return roles.length > 0 ? roles : ['viewer']
}

function strongestRole(roles: readonly DocRole[]): DocRole {
  return roles.reduce((best, role) => (ROLE_RANK[role] > ROLE_RANK[best] ? role : best), 'viewer')
}

/** Same-origin paths only, so a crafted link cannot bounce users off-site. */
export function sanitizeReturnTo(value: string | undefined, fallback = '/web.html'): string {
  if (!value || !value.startsWith('/') || value.startsWith('//') || value.startsWith('/\\')) {
    return fallback
  }
  return value
}

function base64url(bytes: Uint8Array): string {
  return Buffer.from(bytes).toString('base64url')
}

function tenantFromPayload(payload: JWTPayload, claim: string): string {
  const value = payload[claim]
  if (typeof value !== 'string' || !value) {
    throw new UnauthorizedError(`token is missing the ${claim} claim`)
  }
  try {
    return assertSafeId(value, 'tenant id')
  } catch {
    throw new UnauthorizedError('token tenant claim is not a valid id')
  }
}

function userFromPayload(payload: JWTPayload): string {
  if (typeof payload.sub !== 'string' || !payload.sub) {
    throw new UnauthorizedError('token is missing a subject')
  }
  const candidate = payload.sub.trim().replace(/[^A-Za-z0-9@|:._-]/g, '_').slice(0, 128)
  try {
    return assertUserId(candidate)
  } catch {
    throw new UnauthorizedError('token subject is not a valid user id')
  }
}

class DevAuthService implements AuthService {
  constructor(
    private readonly config: ApiConfig,
    private readonly store: DocumentRepository,
  ) {}

  metadata(): AuthMetadata {
    return { mode: 'dev', issuer: null, audience: null, loginUrl: null }
  }

  async resolve(req: IncomingMessage): Promise<AuthResult> {
    const tenantId = assertSafeId(
      header(req, 'x-genoffice-tenant') ?? this.config.devTenantId,
      'tenant id',
    )
    const userId = assertUserId(header(req, 'x-genoffice-user') ?? this.config.devUserId)
    await this.store.ensurePrincipal(tenantId, userId, 'owner')
    return {
      context: { tenantId, userId, roles: ['owner'], requestId: randomUUID() },
      method: 'dev',
    }
  }

  async createSession(): Promise<SessionResult> {
    throw new BadRequestError('OIDC is not enabled')
  }

  clearSession(): string[] {
    return []
  }

  verifyCsrf(): void {}
}

class OidcAuthService implements AuthService {
  private readonly keyResolver: JWTVerifyGetKey
  private readonly secretKey: Uint8Array
  private readonly fetchImpl: typeof fetch
  private discoveryPromise?: Promise<{ authorizationEndpoint: string; tokenEndpoint: string }>

  constructor(
    private readonly settings: AuthSettings,
    private readonly store: DocumentRepository,
    keyResolver?: JWTVerifyGetKey,
    fetchImpl?: typeof fetch,
  ) {
    if (settings.sessionSecret.length < 32) {
      throw new Error('SESSION_SECRET must be at least 32 characters when AUTH_MODE=oidc')
    }
    this.secretKey = new TextEncoder().encode(settings.sessionSecret)
    this.fetchImpl = fetchImpl ?? globalThis.fetch
    this.keyResolver =
      keyResolver ??
      createRemoteJWKSet(
        new URL(
          settings.jwksUri ??
            `${(settings.issuer ?? '').replace(/\/+$/, '')}/.well-known/jwks.json`,
        ),
      )
  }

  private async verifyOidc(token: string): Promise<JWTPayload> {
    try {
      const { payload } = await jwtVerify(token, this.keyResolver, {
        issuer: this.settings.issuer,
        audience: this.settings.audience,
      })
      return payload
    } catch {
      throw new UnauthorizedError('invalid or expired OIDC token')
    }
  }

  private async verifySession(token: string): Promise<JWTPayload> {
    try {
      const { payload } = await jwtVerify(token, this.secretKey, {
        issuer: SESSION_ISSUER,
        audience: SESSION_AUDIENCE,
      })
      return payload
    } catch {
      throw new UnauthorizedError('invalid or expired session')
    }
  }

  private async contextFromPayload(payload: JWTPayload): Promise<RequestContext> {
    const tenantId = tenantFromPayload(payload, this.settings.tenantClaim)
    const userId = userFromPayload(payload)
    const roles = rolesFromPayload(payload, this.settings.rolesClaim)
    // JIT provisioning keeps the first OIDC login usable; replace with SCIM or
    // an admin-approved membership flow before exposing this to untrusted IdPs.
    await this.store.ensurePrincipal(tenantId, userId, strongestRole(roles))
    return { tenantId, userId, roles, requestId: randomUUID() }
  }

  async resolve(req: IncomingMessage): Promise<AuthResult> {
    const bearer = header(req, 'authorization')?.match(/^Bearer\s+(.+)$/i)?.[1]
    if (bearer) {
      const payload = await this.verifyOidc(bearer)
      return { context: await this.contextFromPayload(payload), method: 'bearer' }
    }

    const token = parseCookies(header(req, 'cookie'))[SESSION_COOKIE]
    if (token) {
      const payload = await this.verifySession(token)
      return { context: await this.contextFromPayload(payload), method: 'cookie' }
    }

    throw new UnauthorizedError('missing bearer token or session cookie')
  }

  metadata(): AuthMetadata {
    return {
      mode: 'oidc',
      issuer: this.settings.issuer ?? null,
      audience: this.settings.audience ?? null,
      loginUrl: this.settings.clientId ? '/api/auth/oidc/authorize' : null,
    }
  }

  private async discovery(): Promise<{
    authorizationEndpoint: string
    tokenEndpoint: string
  }> {
    if (this.settings.authorizationEndpoint && this.settings.tokenEndpoint) {
      return {
        authorizationEndpoint: this.settings.authorizationEndpoint,
        tokenEndpoint: this.settings.tokenEndpoint,
      }
    }
    this.discoveryPromise ??= (async () => {
      const issuer = (this.settings.issuer ?? '').replace(/\/+$/, '')
      const response = await this.fetchImpl(`${issuer}/.well-known/openid-configuration`, {
        headers: { accept: 'application/json' },
      })
      if (!response.ok) {
        throw new ApiError(502, 'oidc_discovery_failed', 'OIDC discovery document is unavailable')
      }
      const doc = (await response.json()) as {
        authorization_endpoint?: string
        token_endpoint?: string
      }
      const authorizationEndpoint = this.settings.authorizationEndpoint ?? doc.authorization_endpoint
      const tokenEndpoint = this.settings.tokenEndpoint ?? doc.token_endpoint
      if (!authorizationEndpoint || !tokenEndpoint) {
        throw new ApiError(502, 'oidc_discovery_failed', 'OIDC discovery is missing endpoints')
      }
      return { authorizationEndpoint, tokenEndpoint }
    })()
    return this.discoveryPromise
  }

  async beginLogin(input: BeginLoginInput): Promise<BeginLoginResult> {
    if (!this.settings.clientId) {
      throw new BadRequestError('OIDC_CLIENT_ID is required for the browser login flow')
    }
    const { authorizationEndpoint } = await this.discovery()
    const state = randomUUID()
    const verifier = base64url(randomBytes(32))
    const challenge = base64url(createHash('sha256').update(verifier).digest())
    const returnTo = sanitizeReturnTo(input.returnTo)

    const stateToken = await new SignJWT({ v: verifier, r: returnTo })
      .setProtectedHeader({ alg: 'HS256' })
      .setSubject(state)
      .setIssuer(STATE_ISSUER)
      .setAudience(SESSION_AUDIENCE)
      .setIssuedAt()
      .setExpirationTime(`${STATE_TTL_SECONDS}s`)
      .sign(this.secretKey)

    const url = new URL(authorizationEndpoint)
    url.searchParams.set('response_type', 'code')
    url.searchParams.set('client_id', this.settings.clientId)
    url.searchParams.set('redirect_uri', input.redirectUri)
    url.searchParams.set('scope', this.settings.scopes.join(' '))
    url.searchParams.set('state', state)
    url.searchParams.set('code_challenge', challenge)
    url.searchParams.set('code_challenge_method', 'S256')

    return {
      location: url.toString(),
      cookies: [
        `${cookie(STATE_COOKIE, stateToken, STATE_TTL_SECONDS, this.settings.secureCookies)}; HttpOnly`,
      ],
    }
  }

  async completeLogin(input: CompleteLoginInput): Promise<CompleteLoginResult> {
    const clearState = `${cookie(STATE_COOKIE, '', 0, this.settings.secureCookies)}; HttpOnly`

    if (input.error) {
      throw new UnauthorizedError(`OIDC login refused: ${input.error}`)
    }
    if (!input.code || !input.state || !input.stateToken) {
      throw new BadRequestError('OIDC callback is missing code, state or state cookie')
    }

    let statePayload: JWTPayload
    try {
      const { payload } = await jwtVerify(input.stateToken, this.secretKey, {
        issuer: STATE_ISSUER,
        audience: SESSION_AUDIENCE,
      })
      statePayload = payload
    } catch {
      throw new ForbiddenError('OIDC state cookie is invalid or expired')
    }
    if (statePayload.sub !== input.state) {
      throw new ForbiddenError('OIDC state does not match the callback')
    }

    const verifier = typeof statePayload.v === 'string' ? statePayload.v : ''
    if (!verifier) throw new ForbiddenError('OIDC state is missing the PKCE verifier')

    const { tokenEndpoint } = await this.discovery()
    const form = new URLSearchParams({
      grant_type: 'authorization_code',
      code: input.code,
      redirect_uri: input.redirectUri,
      client_id: this.settings.clientId ?? '',
      code_verifier: verifier,
    })
    if (this.settings.clientSecret) form.set('client_secret', this.settings.clientSecret)

    const response = await this.fetchImpl(tokenEndpoint, {
      method: 'POST',
      headers: {
        'content-type': 'application/x-www-form-urlencoded',
        accept: 'application/json',
      },
      body: form,
    })
    if (!response.ok) {
      throw new UnauthorizedError('OIDC token exchange failed')
    }
    const tokens = (await response.json()) as { id_token?: string }
    if (!tokens.id_token) {
      throw new UnauthorizedError('OIDC token response has no id_token')
    }

    const payload = await this.verifyOidc(tokens.id_token)
    const context = await this.contextFromPayload(payload)
    const session = await this.issueSession(context)

    return {
      cookies: [...session.cookies, clearState],
      redirectTo: sanitizeReturnTo(
        typeof statePayload.r === 'string' ? statePayload.r : undefined,
      ),
    }
  }

  async createSession(token: string): Promise<SessionResult> {
    if (!token) throw new BadRequestError('token required')
    const payload = await this.verifyOidc(token)
    const context = await this.contextFromPayload(payload)
    return { result: { context, method: 'cookie' }, ...(await this.issueSession(context)) }
  }

  private async issueSession(
    context: RequestContext,
  ): Promise<{ cookies: string[]; csrfToken: string }> {
    const csrfToken = randomUUID()
    const sessionToken = await new SignJWT({
      [this.settings.tenantClaim]: context.tenantId,
      [this.settings.rolesClaim]: context.roles,
    })
      .setProtectedHeader({ alg: 'HS256' })
      .setSubject(context.userId)
      .setIssuer(SESSION_ISSUER)
      .setAudience(SESSION_AUDIENCE)
      .setIssuedAt()
      .setExpirationTime(`${this.settings.sessionTtlSeconds}s`)
      .sign(this.secretKey)

    return {
      csrfToken,
      cookies: [
        `${cookie(
          SESSION_COOKIE,
          sessionToken,
          this.settings.sessionTtlSeconds,
          this.settings.secureCookies,
        )}; HttpOnly`,
        cookie(CSRF_COOKIE, csrfToken, this.settings.sessionTtlSeconds, this.settings.secureCookies),
      ],
    }
  }

  clearSession(): string[] {
    return [
      `${cookie(SESSION_COOKIE, '', 0, this.settings.secureCookies)}; HttpOnly`,
      cookie(CSRF_COOKIE, '', 0, this.settings.secureCookies),
    ]
  }

  verifyCsrf(req: IncomingMessage): void {
    const cookies = parseCookies(header(req, 'cookie'))
    const expected = cookies[CSRF_COOKIE]
    const actual = header(req, 'x-genoffice-csrf')
    if (!expected || !actual || expected !== actual) {
      throw new ForbiddenError('CSRF token missing or invalid')
    }
  }
}

export function createAuthService(config: ApiConfig, store: DocumentRepository): AuthService {
  return config.auth.mode === 'dev'
    ? new DevAuthService(config, store)
    : new OidcAuthService(config.auth, store)
}

/** Test seam: build an OIDC service with a local key set instead of a JWKS URL. */
export function createOidcAuthService(
  settings: AuthSettings,
  store: DocumentRepository,
  keyResolver: JWTVerifyGetKey,
  fetchImpl?: typeof fetch,
): AuthService {
  return new OidcAuthService(settings, store, keyResolver, fetchImpl)
}
