import { createHash, randomUUID } from 'node:crypto'
import { badRequest } from './errors.js'

export const NAME_MAX = 200
export const MIME_MAX = 128
export const LIST_MAX = 100
export const LIST_DEFAULT = 20

export function clampLimit(value: unknown, fallback = LIST_DEFAULT): number {
  const parsed = typeof value === 'number' ? value : Number(value)
  if (!Number.isFinite(parsed) || parsed <= 0) return fallback
  return Math.min(Math.floor(parsed), LIST_MAX)
}

/** Drops any directory part and control characters; names are display-only. */
export function normalizeName(input: unknown): string {
  const raw = typeof input === 'string' ? input : ''
  const leaf = raw.split(/[\\/]/).pop() ?? ''
  // eslint-disable-next-line no-control-regex
  const cleaned = leaf.replace(/[\u0000-\u001f\u007f]/g, '').trim()
  if (!cleaned) return 'Untitled.docx'
  return cleaned.slice(0, NAME_MAX)
}

export function normalizeMime(input: unknown): string {
  const raw = typeof input === 'string' ? input.trim().toLowerCase() : ''
  const mime = /^[\w.+-]+\/[\w.+-]+$/.test(raw) ? raw : 'application/octet-stream'
  return mime.slice(0, MIME_MAX)
}

export function sha256Hex(bytes: Uint8Array): string {
  return createHash('sha256').update(bytes).digest('hex')
}

export function newId(prefix: string): string {
  return `${prefix}_${randomUUID().replace(/-/g, '')}`
}

export function nowIso(): string {
  return new Date().toISOString()
}

/** Keyset pagination on (updatedAt DESC, id DESC) — stable while writers land. */
export function encodeCursor(updatedAt: string, id: string): string {
  return Buffer.from(`${updatedAt}|${id}`, 'utf8').toString('base64url')
}

export function decodeCursor(cursor: unknown): { updatedAt: string; id: string } | null {
  if (typeof cursor !== 'string' || !cursor) return null
  let decoded: string
  try {
    decoded = Buffer.from(cursor, 'base64url').toString('utf8')
  } catch {
    throw badRequest('cursor is not valid')
  }
  const index = decoded.indexOf('|')
  if (index <= 0) throw badRequest('cursor is not valid')
  return { updatedAt: decoded.slice(0, index), id: decoded.slice(index + 1) }
}
