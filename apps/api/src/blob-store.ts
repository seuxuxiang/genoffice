import { notFound } from './errors.js'

export interface BlobStore {
  write(key: string, bytes: Uint8Array): Promise<void>
  read(key: string): Promise<Uint8Array>
  readRange(key: string, start: number, end: number): Promise<Uint8Array>
  size(key: string): Promise<number>
  remove?(key: string): Promise<void>
}

/** `t/<tenant>/d/<document>/v/<version>`; versions are immutable, deletes are soft. */
export function blobKeyFor(tenantId: string, documentId: string, version: number): string {
  return `t/${assertSegment(tenantId)}/d/${assertSegment(documentId)}/v/${version}`
}

export function assertSegment(segment: string): string {
  if (!segment || segment === '.' || segment === '..') {
    throw notFound('blob key is not valid')
  }
  if (/[\\/\u0000]/.test(segment)) throw notFound('blob key is not valid')
  return segment
}
