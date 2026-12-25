/**
 * CSRF for cookie-authenticated writes.
 *
 * The OIDC session endpoint sets a readable `genoffice_csrf` cookie; the server
 * requires the same value in `x-genoffice-csrf` on POST/PUT/PATCH/DELETE when
 * the request authenticates via the HttpOnly session cookie (double submit).
 */
export const CSRF_COOKIE = 'genoffice_csrf'
export const CSRF_HEADER = 'x-genoffice-csrf'

/** Reads the CSRF token from a `Cookie`-style string; empty in non-browser hosts. */
export function readCsrfCookie(source?: string): string | null {
  const browserCookie = (globalThis as { document?: { cookie?: string } }).document?.cookie
  const value = source ?? browserCookie ?? ''
  if (!value) return null
  for (const part of value.split(';')) {
    const index = part.indexOf('=')
    if (index < 0) continue
    if (part.slice(0, index).trim() !== CSRF_COOKIE) continue
    const raw = part.slice(index + 1).trim()
    try {
      return decodeURIComponent(raw)
    } catch {
      return raw
    }
  }
  return null
}

/** Resolves the token per request so a login/logout can swap it at runtime. */
export type CsrfProvider = () => string | null | undefined

export function resolveCsrf(provider?: CsrfProvider): string | null {
  const token = provider ? provider() : readCsrfCookie()
  return token ? token : null
}
