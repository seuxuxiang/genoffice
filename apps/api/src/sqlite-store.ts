import type { DocumentVersionMeta } from '@genoffice/host-contract'
import {
  decodeCursor,
  encodeCursor,
  type DocumentRecord,
  type ListQuery,
  type ListResult,
  type Repository,
  type VersionRecord,
} from './repository'

interface Row {
  id: string
  tenant_id: string
  owner_id: string
  app_id: string
  name: string
  mime: string
  size_bytes: number
  version: number
  blob_key: string
  created_at: number
  updated_at: number
}

function toRecord(row: Row): DocumentRecord {
  return {
    id: row.id,
    tenantId: row.tenant_id,
    ownerId: row.owner_id,
    appId: row.app_id as DocumentRecord['appId'],
    name: row.name,
    mime: row.mime,
    sizeBytes: row.size_bytes,
    version: row.version,
    blobKey: row.blob_key,
    createdAt: row.created_at,
    updatedAt: row.updated_at,
  }
}

/**
 * `DB_DRIVER=sqlite`: one file, zero services, the default. Uses the built-in
 * `node:sqlite` (Node ≥ 22.5), so the driver is loaded lazily and only when chosen.
 */
export class SqliteRepository implements Repository {
  private db: import('node:sqlite').DatabaseSync | null = null

  constructor(private readonly path: string) {}

  async init(): Promise<void> {
    const { DatabaseSync } = await import('node:sqlite')
    const { mkdir } = await import('node:fs/promises')
    const { dirname } = await import('node:path')
    await mkdir(dirname(this.path), { recursive: true })
    this.db = new DatabaseSync(this.path)
    this.db.exec(`
      PRAGMA journal_mode = WAL;
      PRAGMA busy_timeout = 5000;
      CREATE TABLE IF NOT EXISTS documents (
        id TEXT PRIMARY KEY,
        tenant_id TEXT NOT NULL,
        owner_id TEXT NOT NULL,
        app_id TEXT NOT NULL,
        name TEXT NOT NULL,
        mime TEXT NOT NULL,
        size_bytes INTEGER NOT NULL,
        version INTEGER NOT NULL,
        blob_key TEXT NOT NULL,
        created_at INTEGER NOT NULL,
        updated_at INTEGER NOT NULL
      );
      CREATE INDEX IF NOT EXISTS documents_tenant_app
        ON documents (tenant_id, app_id, updated_at DESC, id DESC);
      CREATE TABLE IF NOT EXISTS document_versions (
        document_id TEXT NOT NULL,
        version INTEGER NOT NULL,
        blob_key TEXT NOT NULL,
        size_bytes INTEGER NOT NULL,
        created_at INTEGER NOT NULL,
        created_by TEXT NOT NULL,
        PRIMARY KEY (document_id, version)
      );
    `)
  }

  async close(): Promise<void> {
    this.db?.close()
    this.db = null
  }

  private get handle(): import('node:sqlite').DatabaseSync {
    if (!this.db) throw new Error('SqliteRepository 未初始化')
    return this.db
  }

  async list(tenantId: string, query: ListQuery): Promise<ListResult> {
    const where: string[] = ['tenant_id = ?']
    const params: Array<string | number> = [tenantId]
    if (query.app) {
      where.push('app_id = ?')
      params.push(query.app)
    }
    if (query.q) {
      where.push('name LIKE ?')
      params.push(`%${query.q}%`)
    }
    const cursor = query.cursor ? decodeCursor(query.cursor) : null
    if (cursor) {
      where.push('(updated_at < ? OR (updated_at = ? AND id < ?))')
      params.push(cursor.updatedAt, cursor.updatedAt, cursor.id)
    }
    const rows = this.handle
      .prepare(
        `SELECT * FROM documents WHERE ${where.join(' AND ')}
         ORDER BY updated_at DESC, id DESC LIMIT ?`,
      )
      .all(...params, query.limit + 1) as unknown as Row[]
    const items = rows.slice(0, query.limit).map(toRecord)
    const hasMore = rows.length > query.limit
    return hasMore && items.length > 0
      ? { items, nextCursor: encodeCursor(items[items.length - 1]!) }
      : { items }
  }

  async get(tenantId: string, id: string): Promise<DocumentRecord | null> {
    const row = this.handle
      .prepare('SELECT * FROM documents WHERE id = ? AND tenant_id = ?')
      .get(id, tenantId) as unknown as Row | undefined
    return row ? toRecord(row) : null
  }

  async create(record: DocumentRecord): Promise<void> {
    this.handle.exec('BEGIN IMMEDIATE')
    try {
      this.handle
        .prepare(
          `INSERT INTO documents
             (id, tenant_id, owner_id, app_id, name, mime, size_bytes, version, blob_key, created_at, updated_at)
           VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`,
        )
        .run(
          record.id,
          record.tenantId,
          record.ownerId,
          record.appId,
          record.name,
          record.mime,
          record.sizeBytes,
          record.version,
          record.blobKey,
          record.createdAt,
          record.updatedAt,
        )
      this.insertVersion(record, record.ownerId)
      this.handle.exec('COMMIT')
    } catch (error) {
      this.handle.exec('ROLLBACK')
      throw error
    }
  }

  private insertVersion(record: DocumentRecord, createdBy: string): void {
    this.handle
      .prepare(
        `INSERT INTO document_versions (document_id, version, blob_key, size_bytes, created_at, created_by)
         VALUES (?, ?, ?, ?, ?, ?)`,
      )
      .run(record.id, record.version, record.blobKey, record.sizeBytes, record.updatedAt, createdBy)
  }

  async commitVersion(next: DocumentRecord, expectedVersion: number): Promise<boolean> {
    this.handle.exec('BEGIN IMMEDIATE')
    try {
      const result = this.handle
        .prepare(
          `UPDATE documents
              SET version = ?, blob_key = ?, size_bytes = ?, mime = ?, updated_at = ?
            WHERE id = ? AND tenant_id = ? AND version = ?`,
        )
        .run(
          next.version,
          next.blobKey,
          next.sizeBytes,
          next.mime,
          next.updatedAt,
          next.id,
          next.tenantId,
          expectedVersion,
        )
      if (Number(result.changes) !== 1) {
        this.handle.exec('ROLLBACK')
        return false
      }
      this.insertVersion(next, next.ownerId)
      this.handle.exec('COMMIT')
      return true
    } catch (error) {
      this.handle.exec('ROLLBACK')
      throw error
    }
  }

  async rename(tenantId: string, id: string, name: string): Promise<DocumentRecord | null> {
    const updated = this.handle
      .prepare('UPDATE documents SET name = ?, updated_at = ? WHERE id = ? AND tenant_id = ?')
      .run(name, Date.now(), id, tenantId)
    if (Number(updated.changes) !== 1) return null
    return this.get(tenantId, id)
  }

  async remove(tenantId: string, id: string): Promise<boolean> {
    this.handle.exec('BEGIN IMMEDIATE')
    try {
      const result = this.handle
        .prepare('DELETE FROM documents WHERE id = ? AND tenant_id = ?')
        .run(id, tenantId)
      if (Number(result.changes) !== 1) {
        this.handle.exec('ROLLBACK')
        return false
      }
      this.handle.prepare('DELETE FROM document_versions WHERE document_id = ?').run(id)
      this.handle.exec('COMMIT')
      return true
    } catch (error) {
      this.handle.exec('ROLLBACK')
      throw error
    }
  }

  async listVersions(tenantId: string, id: string): Promise<DocumentVersionMeta[]> {
    if (!(await this.get(tenantId, id))) return []
    const rows = this.handle
      .prepare(
        `SELECT document_id, version, size_bytes, created_at, created_by
           FROM document_versions WHERE document_id = ? ORDER BY version DESC`,
      )
      .all(id) as unknown as Array<{
      document_id: string
      version: number
      size_bytes: number
      created_at: number
      created_by: string
    }>
    return rows.map((row) => ({
      documentId: row.document_id,
      version: row.version,
      sizeBytes: row.size_bytes,
      createdAt: row.created_at,
      createdBy: row.created_by,
    }))
  }

  async getVersion(tenantId: string, id: string, version: number): Promise<VersionRecord | null> {
    if (!(await this.get(tenantId, id))) return null
    const row = this.handle
      .prepare(
        `SELECT document_id, version, blob_key, size_bytes, created_at, created_by
           FROM document_versions WHERE document_id = ? AND version = ?`,
      )
      .get(id, version) as unknown as
      | {
          document_id: string
          version: number
          blob_key: string
          size_bytes: number
          created_at: number
          created_by: string
        }
      | undefined
    return row
      ? {
          documentId: row.document_id,
          version: row.version,
          blobKey: row.blob_key,
          sizeBytes: row.size_bytes,
          createdAt: row.created_at,
          createdBy: row.created_by,
        }
      : null
  }
}
