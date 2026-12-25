import type { HostRpcResponse, HostTransport } from '@genoffice/host-contract'
import { CSRF_HEADER, resolveCsrf, type CsrfProvider } from './csrf.js'

export class HostRpcError extends Error {
  constructor(
    readonly code: string,
    message: string,
    readonly status?: number,
  ) {
    super(message)
    this.name = 'HostRpcError'
  }
}

/** Push channel source; a WebSocket adapter implements this later. */
export interface HostEventSource {
  subscribe<T>(channel: string, handler: (payload: T) => void): () => void
}

export interface HttpTransportOptions {
  /** same origin by default, so relative URLs work in the browser */
  baseUrl?: string
  fetch?: typeof fetch
  /** auth / tenant headers, read on every call so a login can swap them */
  headers?: () => Record<string, string>
  /** CSRF token for cookie-authenticated writes; defaults to the csrf cookie */
  csrf?: CsrfProvider
  events?: HostEventSource
}

export interface HttpHostTransport extends HostTransport {
  /** local fan-out, used by tests and by push adapters */
  emit<T>(channel: string, payload: T): void
}

/**
 * `invoke` posts the legacy channel name to `/api/rpc`; the server keeps the
 * channel names during the migration, so editor code does not have to learn a
 * new API before the domain services exist.
 */
export function createHttpTransport(options: HttpTransportOptions = {}): HttpHostTransport {
  const baseUrl = (options.baseUrl ?? '').replace(/\/+$/, '')
  const request = options.fetch ?? globalThis.fetch
  const listeners = new Map<string, Set<(payload: unknown) => void>>()

  function emit<T>(channel: string, payload: T): void {
    for (const listener of listeners.get(channel) ?? []) listener(payload)
  }

  async function invoke<T>(channel: string, ...args: unknown[]): Promise<T> {
    const csrf = resolveCsrf(options.csrf)
    const response = await request(`${baseUrl}/api/rpc`, {
      method: 'POST',
      credentials: 'include',
      headers: {
        'content-type': 'application/json',
        ...(csrf ? { [CSRF_HEADER]: csrf } : {}),
        ...options.headers?.(),
      },
      body: JSON.stringify({ c: channel, a: args }),
    })

    const text = await response.text()
    let parsed: unknown = null
    if (text) {
      try {
        parsed = JSON.parse(text)
      } catch {
        parsed = null
      }
    }

    if (!response.ok) {
      const error = (parsed as { error?: { code?: string; message?: string } } | null)?.error
      throw new HostRpcError(
        error?.code ?? `http_${response.status}`,
        error?.message ?? `HTTP ${response.status}`,
        response.status,
      )
    }

    const envelope = parsed as HostRpcResponse<T> | null
    if (!envelope || envelope.ok !== true) {
      const error = (envelope as { error?: { code?: string; message?: string } } | null)?.error
      throw new HostRpcError(
        error?.code ?? 'rpc_failed',
        error?.message ?? `RPC ${channel} failed`,
        response.status,
      )
    }
    return envelope.result
  }

  return {
    invoke,
    send(channel: string, ...args: unknown[]): void {
      // Commands are fire-and-forget, matching `ipcRenderer.send`.
      void invoke(channel, ...args).catch(() => {})
    },
    on<T>(channel: string, handler: (payload: T) => void): () => void {
      const set = listeners.get(channel) ?? new Set<(payload: unknown) => void>()
      set.add(handler as (payload: unknown) => void)
      listeners.set(channel, set)
      const remote = options.events?.subscribe(channel, (payload) => emit(channel, payload))
      return () => {
        set.delete(handler as (payload: unknown) => void)
        if (set.size === 0) listeners.delete(channel)
        remote?.()
      }
    },
    emit,
  }
}
