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

interface PgRow {
  id: string
  tenant_id: string
  owner_id: string
  app_id: string
  name: string
  mime: string
  size_bytes: string | number
  version: number
  blob_key: string
  created_at: string | number
  updated_at: string | number
}

function toRecord(row: PgRow): DocumentRecord {
  return {
    id: row.id,
    tenantId: row.tenant_id,
    ownerId: row.owner_id,
    appId: row.app_id as DocumentRecord['appId'],
    name: row.name,
    mime: row.mime,
    sizeBytes: Number(row.size_bytes),
    version: row.version,
    blobKey: row.blob_key,
    createdAt: Number(row.created_at),
    updatedAt: Number(row.updated_at),
  }
}

/**
 * `DB_DRIVER=postgres`: the multi-instance deployment. `pg` is imported lazily
 * so a SQLite install never needs the package present.
 */
export class PostgresRepository implements Repository {
  private pool: import('pg').Pool | null = null

  constructor(private readonly url: string) {}

  async init(): Promise<void> {
    const { Pool } = await import('pg')
    this.pool = new Pool({ connectionString: this.url })
    await this.pool.query(`
      CREATE TABLE IF NOT EXISTS documents (
        id TEXT PRIMARY KEY,
        tenant_id TEXT NOT NULL,
        owner_id TEXT NOT NULL,
        app_id TEXT NOT NULL,
        name TEXT NOT NULL,
        mime TEXT NOT NULL,
        size_bytes BIGINT NOT NULL,
        version INTEGER NOT NULL,
        blob_key TEXT NOT NULL,
        created_at BIGINT NOT NULL,
        updated_at BIGINT NOT NULL
      );
      CREATE INDEX IF NOT EXISTS documents_tenant_app
        ON documents (tenant_id, app_id, updated_at DESC, id DESC);
      CREATE TABLE IF NOT EXISTS document_versions (
        document_id TEXT NOT NULL,
        version INTEGER NOT NULL,
        blob_key TEXT NOT NULL,
        size_bytes BIGINT NOT NULL,
        created_at BIGINT NOT NULL,
        created_by TEXT NOT NULL,
        PRIMARY KEY (document_id, version)
      );
    `)
  }

  async close(): Promise<void> {
    await this.pool?.end()
    this.pool = null
  }

  private get db(): import('pg').Pool {
    if (!this.pool) throw new Error('PostgresRepository 未初始化')
    return this.pool
  }

  async list(tenantId: string, query: ListQuery): Promise<ListResult> {
    const where = ['tenant_id = $1']
    const params: Array<string | number> = [tenantId]
    if (query.app) {
      params.push(query.app)
      where.push(`app_id = $${params.length}`)
    }
    if (query.q) {
      params.push(`%${query.q}%`)
      where.push(`name ILIKE $${params.length}`)
    }
    const cursor = query.cursor ? decodeCursor(query.cursor) : null
    if (cursor) {
      params.push(cursor.updatedAt, cursor.updatedAt, cursor.id)
      where.push(
        `(updated_at < $${params.length - 2} OR (updated_at = $${params.length - 1} AND id < $${params.length}))`,
      )
    }
    params.push(query.limit + 1)
    const result = await this.db.query<PgRow>(
      `SELECT * FROM documents WHERE ${where.join(' AND ')}
       ORDER BY updated_at DESC, id DESC LIMIT $${params.length}`,
      params,
    )
    const items = result.rows.slice(0, query.limit).map(toRecord)
    const hasMore = result.rows.length > query.limit
    return hasMore && items.length > 0
      ? { items, nextCursor: encodeCursor(items[items.length - 1]!) }
      : { items }
  }

  async get(tenantId: string, id: string): Promise<DocumentRecord | null> {
    const result = await this.db.query<PgRow>(
      'SELECT * FROM documents WHERE id = $1 AND tenant_id = $2',
      [id, tenantId],
    )
    return result.rows[0] ? toRecord(result.rows[0]) : null
  }

  async create(record: DocumentRecord): Promise<void> {
    const client = await this.db.connect()
    try {
      await client.query('BEGIN')
      await client.query(
        `INSERT INTO documents
           (id, tenant_id, owner_id, app_id, name, mime, size_bytes, version, blob_key, created_at, updated_at)
         VALUES ($1,$2,$3,$4,$5,$6,$7,$8,$9,$10,$11)`,
        [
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
        ],
      )
      await this.insertVersion(client, record, record.ownerId)
      await client.query('COMMIT')
    } catch (error) {
      await client.query('ROLLBACK')
      throw error
    } finally {
      client.release()
    }
  }

  private async insertVersion(
    client: import('pg').PoolClient,
    record: DocumentRecord,
    createdBy: string,
  ): Promise<void> {
    await client.query(
      `INSERT INTO document_versions (document_id, version, blob_key, size_bytes, created_at, created_by)
       VALUES ($1,$2,$3,$4,$5,$6)`,
      [record.id, record.version, record.blobKey, record.sizeBytes, record.updatedAt, createdBy],
    )
  }

  async commitVersion(next: DocumentRecord, expectedVersion: number): Promise<boolean> {
    const client = await this.db.connect()
    try {
      await client.query('BEGIN')
      const updated = await client.query(
        `UPDATE documents
            SET version = $1, blob_key = $2, size_bytes = $3, mime = $4, updated_at = $5
          WHERE id = $6 AND tenant_id = $7 AND version = $8`,
        [
          next.version,
          next.blobKey,
          next.sizeBytes,
          next.mime,
          next.updatedAt,
          next.id,
          next.tenantId,
          expectedVersion,
        ],
      )
      if (updated.rowCount !== 1) {
        await client.query('ROLLBACK')
        return false
      }
      await this.insertVersion(client, next, next.ownerId)
      await client.query('COMMIT')
      return true
    } catch (error) {
      await client.query('ROLLBACK')
      throw error
    } finally {
      client.release()
    }
  }

  async rename(tenantId: string, id: string, name: string): Promise<DocumentRecord | null> {
    const updated = await this.db.query(
      'UPDATE documents SET name = $1, updated_at = $2 WHERE id = $3 AND tenant_id = $4',
      [name, Date.now(), id, tenantId],
    )
    if (updated.rowCount !== 1) return null
    return this.get(tenantId, id)
  }

  async remove(tenantId: string, id: string): Promise<boolean> {
    const client = await this.db.connect()
    try {
      await client.query('BEGIN')
      const removed = await client.query('DELETE FROM documents WHERE id = $1 AND tenant_id = $2', [
        id,
        tenantId,
      ])
      if (removed.rowCount !== 1) {
        await client.query('ROLLBACK')
        return false
      }
      await client.query('DELETE FROM document_versions WHERE document_id = $1', [id])
      await client.query('COMMIT')
      return true
    } catch (error) {
      await client.query('ROLLBACK')
      throw error
    } finally {
      client.release()
    }
  }

  async listVersions(tenantId: string, id: string): Promise<DocumentVersionMeta[]> {
    if (!(await this.get(tenantId, id))) return []
    const result = await this.db.query(
      `SELECT document_id, version, size_bytes, created_at, created_by
         FROM document_versions WHERE document_id = $1 ORDER BY version DESC`,
      [id],
    )
    return result.rows.map((row) => ({
      documentId: String(row.document_id),
      version: Number(row.version),
      sizeBytes: Number(row.size_bytes),
      createdAt: Number(row.created_at),
      createdBy: String(row.created_by),
    }))
  }

  async getVersion(tenantId: string, id: string, version: number): Promise<VersionRecord | null> {
    if (!(await this.get(tenantId, id))) return null
    const result = await this.db.query(
      `SELECT document_id, version, blob_key, size_bytes, created_at, created_by
         FROM document_versions WHERE document_id = $1 AND version = $2`,
      [id, version],
    )
    const row = result.rows[0]
    return row
      ? {
          documentId: String(row.document_id),
          version: Number(row.version),
          blobKey: String(row.blob_key),
          sizeBytes: Number(row.size_bytes),
          createdAt: Number(row.created_at),
          createdBy: String(row.created_by),
        }
      : null
  }
}
