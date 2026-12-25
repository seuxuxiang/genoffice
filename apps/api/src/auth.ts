import { createHmac, randomBytes, timingSafeEqual } from 'node:crypto'
import type { IncomingMessage } from 'node:http'
import type { HostSession } from '@genoffice/host-contract'
import type { ApiConfig } from './config'

export const SESSION_COOKIE = 'genoffice_session'
export const CSRF_COOKIE = 'genoffice_csrf'
export const CSRF_HEADER = 'x-genoffice-csrf'

interface TokenPayload extends HostSession {
  exp: number
}

export interface ResolvedSession {
  session: HostSession
  /** `cookie` sessions need CSRF on unsafe methods; header-auth sessions do not */
  source: 'cookie' | 'header'
}

export function parseCookies(header: string | undefined): Record<string, string> {
  const out: Record<string, string> = {}
  if (!header) return out
  for (const part of header.split(';')) {
    const eq = part.indexOf('=')
    if (eq < 0) continue
    const key = part.slice(0, eq).trim()
    const value = part.slice(eq + 1).trim()
    if (key !== '') out[key] = decodeURIComponent(value)
  }
  return out
}

function base64url(input: Buffer | string): string {
  return Buffer.from(input).toString('base64url')
}

function hmac(secret: string, data: string): string {
  return createHmac('sha256', secret).update(data).digest('base64url')
}

function safeEqual(a: string, b: string): boolean {
  const left = Buffer.from(a)
  const right = Buffer.from(b)
  return left.length === right.length && timingSafeEqual(left, right)
}

/**
 * Sessions are stateless: a signed cookie carries tenant/user, so any number of
 * API instances share them without a session table. `dev` issues one on first
 * contact; `proxy` trusts the identity headers a reverse proxy sets after it
 * authenticated the reader (the usual SSO gateway arrangement).
 */
export class SessionAuth {
  constructor(private readonly config: ApiConfig) {}

  private sign(payload: TokenPayload): string {
    const body = base64url(JSON.stringify(payload))
    return `${body}.${hmac(this.config.sessionSecret, body)}`
  }

  private verify(token: string): TokenPayload | null {
    const dot = token.lastIndexOf('.')
    if (dot <= 0) return null
    const body = token.slice(0, dot)
    const signature = token.slice(dot + 1)
    if (!safeEqual(signature, hmac(this.config.sessionSecret, body))) return null
    try {
      const payload = JSON.parse(Buffer.from(body, 'base64url').toString('utf8')) as TokenPayload
      if (typeof payload.exp !== 'number' || payload.exp < Date.now()) return null
      if (typeof payload.tenantId !== 'string' || typeof payload.userId !== 'string') return null
      return payload
    } catch {
      return null
    }
  }

  /** The session `req` runs as, or null when it carries none. */
  resolve(req: IncomingMessage): ResolvedSession | null {
    const cookieSession = this.fromCookie(req)
    const headerSession = this.fromHeaders(req)
    if (headerSession) return { session: headerSession, source: 'header' }
    return cookieSession ? { session: cookieSession, source: 'cookie' } : null
  }

  private fromCookie(req: IncomingMessage): HostSession | null {
    const token = parseCookies(req.headers.cookie)[SESSION_COOKIE]
    if (!token) return null
    const payload = this.verify(token)
    if (!payload) return null
    const { exp: _exp, ...session } = payload
    return session
  }

  private fromHeaders(req: IncomingMessage): HostSession | null {
    if (this.config.authMode !== 'proxy') return null
    const header = (name: string): string | null => {
      const value = req.headers[name]
      return typeof value === 'string' && value !== '' ? value : null
    }
    const user = header(this.config.proxyHeaders.user)
    if (!user) return null
    const tenant = header(this.config.proxyHeaders.tenant) ?? this.config.devTenant
    const name = header(this.config.proxyHeaders.name) ?? user
    return { tenantId: tenant, userId: user, displayName: name, mode: 'proxy' }
  }

  /** The identity a `dev` deployment runs as when nobody logged in. */
  devSession(): HostSession {
    return {
      tenantId: this.config.devTenant,
      userId: this.config.devUser,
      displayName: this.config.devDisplayName,
      mode: 'dev',
    }
  }

  issue(session: HostSession): { cookies: string[]; csrfToken: string } {
    const token = this.sign({ ...session, exp: Date.now() + this.config.sessionTtlMs })
    const csrfToken = randomBytes(24).toString('base64url')
    const maxAge = Math.floor(this.config.sessionTtlMs / 1000)
    const cookies = [
      `${SESSION_COOKIE}=${encodeURIComponent(token)}; Path=/; HttpOnly; SameSite=Lax; Max-Age=${maxAge}`,
      // readable by the page on purpose: the double-submit half of CSRF defence
      `${CSRF_COOKIE}=${csrfToken}; Path=/; SameSite=Lax; Max-Age=${maxAge}`,
    ]
    if (this.config.authMode === 'proxy') cookies.push(this.clearProxyCookie())
    return { cookies, csrfToken }
  }

  clear(): string[] {
    return [
      `${SESSION_COOKIE}=; Path=/; HttpOnly; SameSite=Lax; Max-Age=0`,
      `${CSRF_COOKIE}=; Path=/; SameSite=Lax; Max-Age=0`,
    ]
  }

  private clearProxyCookie(): string {
    return `${SESSION_COOKIE}=; Path=/; HttpOnly; SameSite=Lax; Max-Age=0`
  }
  /** Double-submit check for unsafe requests made with a cookie session. */
  csrfOk(req: IncomingMessage): boolean {
    const header = req.headers[CSRF_HEADER]
    const fromHeader = typeof header === 'string' ? header : Array.isArray(header) ? header[0] : null
    const fromCookie = parseCookies(req.headers.cookie)[CSRF_COOKIE]
    return Boolean(fromHeader && fromCookie && safeEqual(fromHeader, fromCookie))
  }
}
