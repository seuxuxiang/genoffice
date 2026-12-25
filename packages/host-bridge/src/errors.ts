import type { DocumentMeta, HostApiErrorCode, HostApiErrorPayload } from '@genoffice/host-contract'

/** Any failed host call; `status` is the HTTP status (0 when the request never left). */
export class HostRpcError extends Error {
  readonly status: number
  readonly code: HostApiErrorCode

  constructor(status: number, code: HostApiErrorCode, message: string) {
    super(message)
    this.name = 'HostRpcError'
    this.status = status
    this.code = code
  }
}

/** The document changed under us (another tab saved first): `current` is the newer server copy. */
export class DocumentConflictError extends HostRpcError {
  readonly current: DocumentMeta | undefined

  constructor(message: string, current?: DocumentMeta) {
    super(409, 'conflict', message)
    this.name = 'DocumentConflictError'
    this.current = current
  }
}

export function hostErrorPayload(error: unknown, fallback: HostApiErrorCode): HostApiErrorPayload {
  if (error instanceof HostRpcError) {
    return { error: { code: error.code, message: error.message } }
  }
  const message = error instanceof Error ? error.message : String(error)
  return { error: { code: fallback, message } }
}
