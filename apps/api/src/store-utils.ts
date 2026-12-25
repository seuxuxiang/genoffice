import { BadRequestError } from './errors.js'

export const NAME_MAX = 255
export const MIME_MAX = 200
export const LIST_MAX = 200

export function clampLimit(value: number | undefined): number {
  const requested = value ?? 50
  return Number.isFinite(requested) ? Math.min(Math.max(requested, 1), LIST_MAX) : 50
}

export function normalizeName(value: string): string {
  const name = typeof value === 'string' ? value.trim() : ''
  if (!name || name.length > NAME_MAX || /[\u0000-\u001f\u007f]/.test(name)) {
    throw new BadRequestError(`name must be 1-${NAME_MAX} printable characters`)
  }
  return name
}

export function normalizeMime(value: string): string {
  const mime = typeof value === 'string' ? value.trim() : ''
  if (!mime || mime.length > MIME_MAX || /[\u0000-\u001f\u007f]/.test(mime)) {
    throw new BadRequestError('invalid mime type')
  }
  return mime
}

export function encodeCursor(updatedAt: string, id: string): string {
  return Buffer.from(JSON.stringify([updatedAt, id]), 'utf8').toString('base64url')
}

export function decodeCursor(cursor: string): { updatedAt: string; id: string } {
  try {
    const value: unknown = JSON.parse(Buffer.from(cursor, 'base64url').toString('utf8'))
    if (
      !Array.isArray(value) ||
      value.length !== 2 ||
      typeof value[0] !== 'string' ||
      typeof value[1] !== 'string'
    ) {
      throw new Error('shape')
    }
    return { updatedAt: value[0], id: value[1] }
  } catch {
    throw new BadRequestError('invalid cursor')
  }
}
