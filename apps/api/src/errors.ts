/** Errors that already know their HTTP shape. Everything else becomes a 500. */
export class ApiError extends Error {
  constructor(
    readonly status: number,
    readonly code: string,
    message: string,
  ) {
    super(message)
    this.name = new.target.name
  }
}

export class BadRequestError extends ApiError {
  constructor(message = 'bad request') {
    super(400, 'bad_request', message)
  }
}

export class UnauthorizedError extends ApiError {
  constructor(message = 'missing credentials') {
    super(401, 'unauthorized', message)
  }
}

export class ForbiddenError extends ApiError {
  constructor(message = 'not allowed') {
    super(403, 'forbidden', message)
  }
}

export class NotFoundError extends ApiError {
  constructor(message = 'not found') {
    super(404, 'not_found', message)
  }
}

export class PayloadTooLargeError extends ApiError {
  constructor(message = 'payload too large') {
    super(413, 'payload_too_large', message)
  }
}

export class PreconditionRequiredError extends ApiError {
  constructor(message = 'If-Match is required') {
    super(428, 'precondition_required', message)
  }
}

export class VersionConflictError extends ApiError {
  constructor(readonly currentVersion: number) {
    super(409, 'version_conflict', 'document was modified by another writer')
  }
}
