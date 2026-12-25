import { badRequest } from './errors.js'

const SAFE_ID = /^[A-Za-z0-9._-]{1,128}$/
const USER_ID = /^[A-Za-z0-9@:._-]{1,128}$/

/** Ids travel in URLs and blob keys, so they stay in a conservative alphabet. */
export function assertSafeId(value: unknown, label: string): string {
  if (typeof value !== 'string' || !SAFE_ID.test(value)) {
    throw badRequest(`${label} is not a valid id`)
  }
  return value
}

export function assertUserId(value: unknown, label = 'userId'): string {
  if (typeof value !== 'string' || !USER_ID.test(value)) {
    throw badRequest(`${label} is not a valid user id`)
  }
  return value
}

export function isSafeId(value: unknown): value is string {
  return typeof value === 'string' && SAFE_ID.test(value)
}
