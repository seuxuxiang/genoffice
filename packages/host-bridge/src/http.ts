import type { HostApiErrorCode, HostApiErrorPayload } from '@genoffice/host-contract'
import { HostRpcError } from './errors'

export const CSRF_COOKIE = 'genoffice_csrf'
export const CSRF_HEADER = 'x-genoffice-csrf'

export interface TransportOptions {
  /** Origin of the API. Default: same origin the page was served from. */
  baseUrl?: string
  fetchImpl?: typeof fetch
  /** CSRF token for unsafe methods. Default: the `genoffice_csrf` cookie. */
  csrfToken?: () => string | null
}

export interface RequestOptions {
  method?: string
  body?: BodyInit | null
  headers?: Record<string, string>
  signal?: AbortSignal
  /** absolute URL instead of one under the API base */
  url?: string
}

export function readCookie(name: string): string | null {
  if (typeof document === 'undefined') return null
  for (const part of document.cookie.split(';')) {
    const [key, ...rest] = part.trim().split('=')
    if (key === name) return decodeURIComponent(rest.join('='))
  }
  return null
}

function isUnsafe(method: string): boolean {
  return method !== 'GET' && method !== 'HEAD'
}

export class Transport {
  private readonly baseUrl: string
  private readonly fetchImpl: typeof fetch
  private readonly csrfToken: () => string | null

  constructor(options: TransportOptions = {}) {
    this.baseUrl = (options.baseUrl ?? '').replace(/\/$/, '')
    this.fetchImpl = options.fetchImpl ?? ((input, init) => fetch(input, init))
    this.csrfToken = options.csrfToken ?? (() => readCookie(CSRF_COOKIE))
  }

  url(path: string): string {
    return `${this.baseUrl}${path}`
  }

  async send(path: string, options: RequestOptions = {}): Promise<Response> {
    const method = (options.method ?? 'GET').toUpperCase()
    const headers = new Headers(options.headers)
    headers.set('accept', 'application/json, application/octet-stream')
    if (isUnsafe(method)) {
      const token = this.csrfToken()
      if (token) headers.set(CSRF_HEADER, token)
    }
    let response: Response
    try {
      response = await this.fetchImpl(options.url ?? this.url(path), {
        method,
        body: options.body ?? undefined,
        headers,
        signal: options.signal,
        credentials: 'same-origin',
      })
    } catch (error) {
      throw new HostRpcError(
        0,
        'internal',
        `无法连接服务器：${error instanceof Error ? error.message : String(error)}`,
      )
    }
    if (!response.ok) throw await this.toError(response)
    return response
  }

  async json<T>(path: string, options: RequestOptions = {}): Promise<T> {
    const response = await this.send(path, {
      ...options,
      headers: { ...(options.headers ?? {}), accept: 'application/json' },
    })
    return (await response.json()) as T
  }

  private async toError(response: Response): Promise<HostRpcError> {
    let code: HostApiErrorCode = 'internal'
    let message = `${response.status} ${response.statusText}`
    try {
      const payload = (await response.json()) as HostApiErrorPayload
      if (payload?.error?.code) code = payload.error.code
      if (payload?.error?.message) message = payload.error.message
    } catch {
      /* a plain-text error body keeps the status line */
    }
    if (response.status === 401) code = 'unauthorized'
    if (response.status === 403 && code === 'internal') code = 'forbidden'
    if (response.status === 404) code = 'not-found'
    if (response.status === 409 && code === 'internal') code = 'conflict'
    if (response.status === 412) code = 'precondition-failed'
    if (response.status === 413) code = 'payload-too-large'
    return new HostRpcError(response.status, code, message)
  }
}
