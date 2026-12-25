/** Errors map 1:1 onto the HTTP contract the host bridge expects. */
export class ApiError extends Error {
  constructor(
    readonly status: number,
    readonly code: string,
    message: string,
  ) {
    super(message)
    this.name = 'ApiError'
  }
}

export function badRequest(message = 'request is not valid'): ApiError {
  return new ApiError(400, 'bad_request', message)
}

export function unauthorized(message = 'authentication required'): ApiError {
  return new ApiError(401, 'unauthorized', message)
}

export function forbidden(message = 'not allowed'): ApiError {
  return new ApiError(403, 'forbidden', message)
}

export function notFound(message = 'not found'): ApiError {
  return new ApiError(404, 'not_found', message)
}

export function payloadTooLarge(message = 'document is too large'): ApiError {
  return new ApiError(413, 'payload_too_large', message)
}

export function preconditionRequired(message = 'if-match is required'): ApiError {
  return new ApiError(428, 'precondition_required', message)
}

/** 409 carries the version the caller lost against, so the editor can retry. */
export class VersionConflictError extends ApiError {
  constructor(readonly currentVersion: number) {
    super(409, 'version_conflict', 'document was modified by another writer')
    this.name = 'VersionConflictError'
  }
}

export function isApiError(error: unknown): error is ApiError {
  return error instanceof ApiError
}
