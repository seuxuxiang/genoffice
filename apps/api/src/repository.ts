import type { DocumentMeta, DocumentVersionMeta } from '@genoffice/host-contract'

export interface DocumentRecord extends DocumentMeta {
  /** blob key of the current version */
  blobKey: string
}

export interface VersionRecord {
  documentId: string
  version: number
  blobKey: string
  sizeBytes: number
  createdAt: number
  createdBy: string
}

export interface ListQuery {
  app?: string
  q?: string
  cursor?: string
  limit: number
}

export interface ListResult {
  items: DocumentRecord[]
  nextCursor?: string
}

export interface Repository {
  init(): Promise<void>
  close(): Promise<void>
  list(tenantId: string, query: ListQuery): Promise<ListResult>
  get(tenantId: string, id: string): Promise<DocumentRecord | null>
  create(record: DocumentRecord): Promise<void>
  /**
   * Write version `next.version` and make it current, but only while the stored
   * document is still at `expectedVersion`. Returns false when another writer got
   * there first — the caller then drops the blob it just stored.
   */
  commitVersion(next: DocumentRecord, expectedVersion: number): Promise<boolean>
  rename(tenantId: string, id: string, name: string): Promise<DocumentRecord | null>
  remove(tenantId: string, id: string): Promise<boolean>
  listVersions(tenantId: string, id: string): Promise<DocumentVersionMeta[]>
  getVersion(tenantId: string, id: string, version: number): Promise<VersionRecord | null>
}

export function encodeCursor(record: Pick<DocumentMeta, 'updatedAt' | 'id'>): string {
  return Buffer.from(`${record.updatedAt}|${record.id}`, 'utf8').toString('base64url')
}

export function decodeCursor(cursor: string): { updatedAt: number; id: string } | null {
  try {
    const raw = Buffer.from(cursor, 'base64url').toString('utf8')
    const bar = raw.indexOf('|')
    if (bar <= 0) return null
    const updatedAt = Number(raw.slice(0, bar))
    const id = raw.slice(bar + 1)
    if (!Number.isFinite(updatedAt) || id === '') return null
    return { updatedAt, id }
  } catch {
    return null
  }
}

/** Cursor comparison for a list ordered by `updatedAt DESC, id DESC`. */
export function isAfterCursor(record: DocumentRecord, cursor: string): boolean {
  const parsed = decodeCursor(cursor)
  if (!parsed) return true
  if (record.updatedAt !== parsed.updatedAt) return record.updatedAt < parsed.updatedAt
  return record.id < parsed.id
}

export function pageFrom(
  records: DocumentRecord[],
  limit: number,
): ListResult {
  const items = records.slice(0, limit)
  const hasMore = records.length > limit
  return hasMore ? { items, nextCursor: encodeCursor(items[items.length - 1]!) } : { items }
}

export function matchesQuery(record: DocumentRecord, query: ListQuery): boolean {
  if (query.app && record.appId !== query.app) return false
  if (query.q) {
    const q = query.q.toLowerCase()
    if (!record.name.toLowerCase().includes(q)) return false
  }
  if (query.cursor && !isAfterCursor(record, query.cursor)) return false
  return true
}
