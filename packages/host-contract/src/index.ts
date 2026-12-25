/**
 * The host boundary.
 *
 * The Electron preload, the browser bridge and the B/S server all speak this
 * contract, so the editor renderers never learn whether they run inside
 * Electron or behind a remote API. Keep this package free of Electron and DOM
 * imports: the server imports it too.
 */

export type TenantId = string
export type UserId = string
export type DocumentId = string

/** Who may do what inside one tenant. `admin` covers membership management. */
export type DocRole = 'owner' | 'admin' | 'editor' | 'viewer'

/** Resolved once per HTTP request / WebSocket connection by the auth layer. */
export interface RequestContext {
  tenantId: TenantId
  userId: UserId
  roles: readonly DocRole[]
  /** correlation id for logs and audit rows */
  requestId: string
}

/** One channel call, as the web bridge posts it to `/api/rpc`. */
export interface HostRpcRequest {
  /** channel name, e.g. `app:get-language` */
  c: string
  /** positional arguments, matching the old preload call */
  a: unknown[]
}

export interface HostRpcErrorBody {
  code: string
  message: string
  retryable?: boolean
}

export type HostRpcResponse<T = unknown> =
  | { ok: true; result: T }
  | { ok: false; error: HostRpcErrorBody }

/**
 * The transport seam. The Electron implementation wraps `ipcRenderer`; the web
 * implementation speaks HTTP for request/response and WebSocket for pushes.
 */
export interface HostTransport {
  invoke<T>(channel: string, ...args: unknown[]): Promise<T>
  send(channel: string, ...args: unknown[]): void
  on<T = unknown>(channel: string, handler: (payload: T) => void): () => void
}

/** Document metadata as every client sees it; never carries bytes. */
export interface DocumentMeta {
  id: DocumentId
  tenantId: TenantId
  name: string
  mime: string
  /** current immutable version number, starting at 1 */
  version: number
  sizeBytes: number
  sha256: string
  createdBy: UserId
  createdAt: string
  updatedAt: string
}

/** One immutable content version. */
export interface DocumentVersionMeta {
  documentId: DocumentId
  version: number
  sizeBytes: number
  sha256: string
  createdBy: UserId
  createdAt: string
}

export interface DocumentListPage {
  documents: DocumentMeta[]
  /** opaque cursor for the next page; null when the list is complete */
  nextCursor: string | null
}

/** The error shape every server route uses for non-2xx replies. */
export interface HostApiError {
  error: {
    code: string
    message: string
    /** set on 409 so the client can retry against the current version */
    currentVersion?: number
  }
}

export { documentVirtualPath, parseDocumentVirtualPath } from './paths.js'
