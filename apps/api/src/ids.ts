import { BadRequestError } from './errors.js'

/** Ids reach filesystem paths and SQL filters; keep them boring. */
const SAFE_ID = /^[A-Za-z0-9][A-Za-z0-9._-]{0,63}$/
/** Externally issued subject ids may contain `@`, `|` or `:` (OIDC, SCIM). */
const SAFE_USER_ID = /^[A-Za-z0-9][A-Za-z0-9@|:._-]{0,127}$/

export function assertSafeId(value: string, label: string): string {
  if (!SAFE_ID.test(value) || value === '.' || value === '..') {
    throw new BadRequestError(`invalid ${label}`)
  }
  return value
}

export function assertUserId(value: string, label = 'user id'): string {
  if (!SAFE_USER_ID.test(value)) {
    throw new BadRequestError(`invalid ${label}`)
  }
  return value
}
