import type { RequestContext } from '@genoffice/host-contract'
import { HostRpcError } from './transport.js'

export interface AuthConfig {
  mode: 'dev' | 'oidc'
  issuer: string | null
  audience: string | null
  loginUrl: string | null
}

export interface AuthSession {
  context: RequestContext
  csrfToken: string
}

export interface AuthClientOptions {
  baseUrl?: string
  fetch?: typeof fetch
}

export interface AuthClient {
  /** Public auth metadata; the SPA uses it to pick the login flow. */
  config(): Promise<AuthConfig>
  /** Trades an OIDC access/ID token for the HttpOnly session cookie. */
  exchange(token: string): Promise<AuthSession>
  logout(): Promise<void>
}

interface ApiErrorBody {
  error?: { code?: string; message?: string }
}

export function createAuthClient(options: AuthClientOptions = {}): AuthClient {
  const baseUrl = (options.baseUrl ?? '').replace(/\/+$/, '')
  const request = options.fetch ?? globalThis.fetch

  async function errorFrom(response: Response): Promise<never> {
    let body: ApiErrorBody | null = null
    try {
      body = (await response.json()) as ApiErrorBody
    } catch {
      body = null
    }
    throw new HostRpcError(
      body?.error?.code ?? `http_${response.status}`,
      body?.error?.message ?? `HTTP ${response.status}`,
      response.status,
    )
  }

  return {
    async config() {
      const response = await request(`${baseUrl}/api/auth/config`, { credentials: 'include' })
      if (!response.ok) await errorFrom(response)
      return (await response.json()) as AuthConfig
    },

    async exchange(token) {
      const response = await request(`${baseUrl}/api/auth/session`, {
        method: 'POST',
        credentials: 'include',
        headers: { 'content-type': 'application/json' },
        body: JSON.stringify({ token }),
      })
      if (!response.ok) await errorFrom(response)
      return (await response.json()) as AuthSession
    },

    async logout() {
      const response = await request(`${baseUrl}/api/auth/logout`, {
        method: 'POST',
        credentials: 'include',
      })
      if (!response.ok) await errorFrom(response)
    },
  }
}
