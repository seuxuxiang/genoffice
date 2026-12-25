/**
 * Contract shared by the docs renderer and every host implementation.
 *
 * The Electron preload and the HTTP bridge expose the same transport surface, so
 * renderer code keeps calling `invoke`/`send`/`on` while the deployment target
 * changes. Document bodies use a versioned resource API on top of that.
 */
export type DocRole = 'owner' | 'admin' | 'editor' | 'viewer'

export type TenantId = string
export type UserId = string

export interface RequestContext {
  tenantId: TenantId
  userId: UserId
  roles: DocRole[]
  requestId: string
}

export interface DocumentMeta {
  id: string
  tenantId: TenantId
  name: string
  mime: string
  version: number
  sizeBytes: number
  sha256: string
  createdBy: UserId
  createdAt: string
  updatedAt: string
}

export interface DocumentVersionMeta {
  documentId: string
  version: number
  sizeBytes: number
  sha256: string
  createdBy: UserId
  createdAt: string
}

export interface DocumentListPage {
  documents: DocumentMeta[]
  nextCursor: string | null
}

export interface HostRpcRequest {
  c: string
  a: unknown[]
}

export type HostRpcResponse<T = unknown> =
  | { ok: true; result: T }
  | { ok: false; error: { code: string; message: string } }

/** The preload surface the docs renderer relies on, minus Electron specifics. */
export interface HostTransport {
  invoke<T = unknown>(channel: string, ...args: unknown[]): Promise<T>
  send(channel: string, ...args: unknown[]): void
  on<T = unknown>(channel: string, handler: (payload: T) => void): () => void
}

export class HostApiError extends Error {
  constructor(
    readonly code: string,
    message: string,
    readonly status?: number,
    /** set on version conflicts so callers can retry against the new head */
    readonly currentVersion?: number,
  ) {
    super(message)
    this.name = 'HostApiError'
  }
}

export { documentVirtualPath, parseDocumentVirtualPath } from './paths.js'
