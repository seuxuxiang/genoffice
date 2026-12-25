import { randomUUID } from 'node:crypto'
import type { Pool, PoolClient } from 'pg'
import type {
  DocRole,
  DocumentListPage,
  DocumentMeta,
  DocumentVersionMeta,
  TenantId,
  UserId,
} from '@genoffice/host-contract'
import { blobKeyFor, type BlobStore } from './blob-store.js'
import {
  BadRequestError,
  NotFoundError,
  PreconditionRequiredError,
  VersionConflictError,
} from './errors.js'
import { assertSafeId, assertUserId } from './ids.js'
import type {
  AuditEntry,
  CreateDocumentInput,
  DocumentRepository,
  ListDocumentsOptions,
  PutContentInput,
  StoredVersion,
} from './repository.js'
import {
  clampLimit,
  decodeCursor,
  encodeCursor,
  normalizeMime,
  normalizeName,
} from './store-utils.js'

interface PgDocumentRow {
  id: string
  tenant_id: string
  name: string
  mime: string
  current_version: number
  deleted_at: Date | null
  created_by: string
  created_at: Date
  updated_at: Date
  sha256: string
  size_bytes: string | number
}

interface PgVersionRow {
  tenant_id: string
  document_id: string
  version: number
  blob_key: string
  sha256: string
  size_bytes: string | number
  created_by: string
  created_at: Date
}

const MIGRATIONS = [
  {
    version: 1,
    sql: `
      CREATE TABLE IF NOT EXISTS tenants (
        id TEXT PRIMARY KEY,
        name TEXT NOT NULL,
        created_at TIMESTAMPTZ NOT NULL
      );

      CREATE TABLE IF NOT EXISTS users (
        id TEXT PRIMARY KEY,
        display_name TEXT NOT NULL,
        created_at TIMESTAMPTZ NOT NULL
      );

      CREATE TABLE IF NOT EXISTS memberships (
        tenant_id TEXT NOT NULL REFERENCES tenants(id) ON DELETE CASCADE,
        user_id TEXT NOT NULL REFERENCES users(id) ON DELETE CASCADE,
        role TEXT NOT NULL CHECK (role IN ('owner', 'admin', 'editor', 'viewer')),
        created_at TIMESTAMPTZ NOT NULL,
        PRIMARY KEY (tenant_id, user_id)
      );

      CREATE TABLE IF NOT EXISTS documents (
        id TEXT PRIMARY KEY,
        tenant_id TEXT NOT NULL REFERENCES tenants(id) ON DELETE CASCADE,
        name TEXT NOT NULL,
        mime TEXT NOT NULL,
        current_version INTEGER NOT NULL,
        deleted_at TIMESTAMPTZ,
        created_by TEXT NOT NULL,
        created_at TIMESTAMPTZ NOT NULL,
        updated_at TIMESTAMPTZ NOT NULL
      );

      CREATE INDEX IF NOT EXISTS documents_tenant_updated
        ON documents (tenant_id, updated_at DESC, id DESC);

      CREATE TABLE IF NOT EXISTS document_versions (
        tenant_id TEXT NOT NULL,
        document_id TEXT NOT NULL REFERENCES documents(id) ON DELETE CASCADE,
        version INTEGER NOT NULL,
        blob_key TEXT NOT NULL,
        sha256 TEXT NOT NULL,
        size_bytes BIGINT NOT NULL,
        created_by TEXT NOT NULL,
        created_at TIMESTAMPTZ NOT NULL,
        PRIMARY KEY (document_id, version)
      );

      CREATE TABLE IF NOT EXISTS audit_logs (
        id BIGSERIAL PRIMARY KEY,
        tenant_id TEXT NOT NULL,
        actor_id TEXT NOT NULL,
        action TEXT NOT NULL,
        target_type TEXT NOT NULL,
        target_id TEXT NOT NULL,
        detail JSONB,
        created_at TIMESTAMPTZ NOT NULL
      );

      CREATE INDEX IF NOT EXISTS audit_tenant_created
        ON audit_logs (tenant_id, created_at DESC);
    `,
  },
]

/**
 * Postgres adapter for the SaaS deployment.
 *
 * Same invariants as the SQLite adapter: every query is tenant-scoped, versions
 * are immutable, and `putContent` locks the current row before bumping it.
 */
export class PostgresDocumentStore implements DocumentRepository {
  constructor(
    private readonly pool: Pool,
    private readonly blobs: BlobStore,
  ) {}

  async migrate(): Promise<void> {
    const client = await this.pool.connect()
    try {
      await client.query(
        'CREATE TABLE IF NOT EXISTS schema_migrations (version INTEGER PRIMARY KEY, applied_at TIMESTAMPTZ NOT NULL)',
      )
      const { rows } = await client.query<{ version: number }>(
        'SELECT version FROM schema_migrations',
      )
      const applied = new Set(rows.map((row) => Number(row.version)))
      for (const migration of MIGRATIONS) {
        if (applied.has(migration.version)) continue
        await client.query('BEGIN')
        try {
          await client.query(migration.sql)
          await client.query('INSERT INTO schema_migrations (version, applied_at) VALUES ($1, $2)', [
            migration.version,
            new Date(),
          ])
          await client.query('COMMIT')
        } catch (err) {
          await client.query('ROLLBACK')
          throw err
        }
      }
    } finally {
      client.release()
    }
  }

  async ensurePrincipal(
    tenantId: TenantId,
    userId: UserId,
    role: DocRole = 'owner',
  ): Promise<void> {
    assertSafeId(tenantId, 'tenant id')
    assertUserId(userId, 'user id')
    const now = new Date()
    await this.pool.query(
      'INSERT INTO tenants (id, name, created_at) VALUES ($1, $2, $3) ON CONFLICT (id) DO NOTHING',
      [tenantId, tenantId, now],
    )
    await this.pool.query(
      'INSERT INTO users (id, display_name, created_at) VALUES ($1, $2, $3) ON CONFLICT (id) DO NOTHING',
      [userId, userId, now],
    )
    await this.pool.query(
      `INSERT INTO memberships (tenant_id, user_id, role, created_at)
       VALUES ($1, $2, $3, $4) ON CONFLICT (tenant_id, user_id) DO NOTHING`,
      [tenantId, userId, role, now],
    )
  }

  async roleOf(tenantId: TenantId, userId: UserId): Promise<DocRole | null> {
    const { rows } = await this.pool.query<{ role: DocRole }>(
      'SELECT role FROM memberships WHERE tenant_id = $1 AND user_id = $2',
      [tenantId, userId],
    )
    return rows[0]?.role ?? null
  }

  async createDocument(input: CreateDocumentInput): Promise<{
    document: DocumentMeta
    version: DocumentVersionMeta
  }> {
    assertSafeId(input.tenantId, 'tenant id')
    assertUserId(input.userId, 'user id')
    if (input.bytes.byteLength === 0) throw new BadRequestError('document content is empty')
    const name = normalizeName(input.name)
    const mime = normalizeMime(input.mime)

    const id = randomUUID()
    const version = 1
    const blobKey = blobKeyFor(input.tenantId, id, version)
    const written = await this.blobs.write(blobKey, input.bytes)
    const now = new Date()

    await this.transaction(async (client) => {
      await client.query(
        `INSERT INTO documents
           (id, tenant_id, name, mime, current_version, deleted_at, created_by, created_at, updated_at)
         VALUES ($1, $2, $3, $4, $5, NULL, $6, $7, $8)`,
        [id, input.tenantId, name, mime, version, input.userId, now, now],
      )
      await client.query(
        `INSERT INTO document_versions
           (tenant_id, document_id, version, blob_key, sha256, size_bytes, created_by, created_at)
         VALUES ($1, $2, $3, $4, $5, $6, $7, $8)`,
        [input.tenantId, id, version, blobKey, written.sha256, written.sizeBytes, input.userId, now],
      )
      await audit(client, input.tenantId, input.userId, 'document.create', 'document', id, {
        name,
      })
    })

    const createdAt = now.toISOString()
    return {
      document: {
        id,
        tenantId: input.tenantId,
        name,
        mime,
        version,
        sizeBytes: written.sizeBytes,
        sha256: written.sha256,
        createdBy: input.userId,
        createdAt,
        updatedAt: createdAt,
      },
      version: {
        documentId: id,
        version,
        sizeBytes: written.sizeBytes,
        sha256: written.sha256,
        createdBy: input.userId,
        createdAt,
      },
    }
  }

  async listDocuments(
    tenantId: TenantId,
    options: ListDocumentsOptions = {},
  ): Promise<DocumentListPage> {
    assertSafeId(tenantId, 'tenant id')
    const limit = clampLimit(options.limit)
    const conditions = ['d.tenant_id = $1', 'd.deleted_at IS NULL']
    const values: unknown[] = [tenantId]
    if (options.cursor) {
      const cursor = decodeCursor(options.cursor)
      conditions.push('(d.updated_at < $2::timestamptz OR (d.updated_at = $2::timestamptz AND d.id < $3))')
      values.push(cursor.updatedAt, cursor.id)
    }
    values.push(limit + 1)
    const { rows } = await this.pool.query<PgDocumentRow>(
      `SELECT d.*, v.sha256, v.size_bytes
       FROM documents d
       JOIN document_versions v
         ON v.document_id = d.id AND v.version = d.current_version
       WHERE ${conditions.join(' AND ')}
       ORDER BY d.updated_at DESC, d.id DESC
       LIMIT $${values.length}`,
      values,
    )
    const hasMore = rows.length > limit
    const page = hasMore ? rows.slice(0, limit) : rows
    const last = page.at(-1)
    return {
      documents: page.map(toDocumentMeta),
      nextCursor:
        hasMore && last ? encodeCursor(iso(last.updated_at), last.id) : null,
    }
  }

  async getDocument(tenantId: TenantId, documentId: string): Promise<DocumentMeta | null> {
    assertSafeId(tenantId, 'tenant id')
    assertSafeId(documentId, 'document id')
    const row = await this.getDocumentRow(tenantId, documentId)
    return row && !row.deleted_at ? toDocumentMeta(row) : null
  }

  async getVersion(
    tenantId: TenantId,
    documentId: string,
    version?: number,
  ): Promise<StoredVersion> {
    assertSafeId(tenantId, 'tenant id')
    assertSafeId(documentId, 'document id')
    const document = await this.getDocumentRow(tenantId, documentId)
    if (!document || document.deleted_at) throw new NotFoundError('document not found')
    const wanted = version ?? document.current_version
    if (!Number.isSafeInteger(wanted) || wanted < 1) throw new BadRequestError('invalid version')
    const { rows } = await this.pool.query<PgVersionRow>(
      `SELECT * FROM document_versions
       WHERE tenant_id = $1 AND document_id = $2 AND version = $3`,
      [tenantId, documentId, wanted],
    )
    const row = rows[0]
    if (!row) throw new NotFoundError('document version not found')
    return {
      meta: toVersionMeta(row),
      blobKey: row.blob_key,
      name: document.name,
      mime: document.mime,
    }
  }

  async listVersions(tenantId: TenantId, documentId: string): Promise<DocumentVersionMeta[]> {
    assertSafeId(tenantId, 'tenant id')
    assertSafeId(documentId, 'document id')
    const document = await this.getDocumentRow(tenantId, documentId)
    if (!document || document.deleted_at) throw new NotFoundError('document not found')
    const { rows } = await this.pool.query<PgVersionRow>(
      `SELECT * FROM document_versions
       WHERE tenant_id = $1 AND document_id = $2
       ORDER BY version DESC`,
      [tenantId, documentId],
    )
    return rows.map(toVersionMeta)
  }

  async putContent(input: PutContentInput): Promise<{
    document: DocumentMeta
    version: DocumentVersionMeta
  }> {
    assertSafeId(input.tenantId, 'tenant id')
    assertSafeId(input.documentId, 'document id')
    if (input.bytes.byteLength === 0) throw new BadRequestError('document content is empty')
    if (!Number.isSafeInteger(input.ifMatch) || input.ifMatch < 1) {
      throw new PreconditionRequiredError('If-Match must be a positive version number')
    }
    const current = await this.getDocumentRow(input.tenantId, input.documentId)
    if (!current || current.deleted_at) throw new NotFoundError('document not found')
    if (Number(current.current_version) !== input.ifMatch) {
      throw new VersionConflictError(Number(current.current_version))
    }

    const nextVersion = Number(current.current_version) + 1
    const blobKey = blobKeyFor(input.tenantId, input.documentId, nextVersion)
    const written = await this.blobs.write(blobKey, input.bytes)
    const now = new Date()
    const mime = input.mime ? normalizeMime(input.mime) : current.mime

    await this.transaction(async (client) => {
      const { rows } = await client.query<{ current_version: number }>(
        `SELECT current_version FROM documents
         WHERE tenant_id = $1 AND id = $2 AND deleted_at IS NULL
         FOR UPDATE`,
        [input.tenantId, input.documentId],
      )
      const fresh = rows[0]
      if (!fresh) throw new NotFoundError('document not found')
      if (Number(fresh.current_version) !== input.ifMatch) {
        throw new VersionConflictError(Number(fresh.current_version))
      }
      await client.query(
        `UPDATE documents
         SET current_version = $1, mime = $2, updated_at = $3
         WHERE tenant_id = $4 AND id = $5`,
        [nextVersion, mime, now, input.tenantId, input.documentId],
      )
      await client.query(
        `INSERT INTO document_versions
           (tenant_id, document_id, version, blob_key, sha256, size_bytes, created_by, created_at)
         VALUES ($1, $2, $3, $4, $5, $6, $7, $8)`,
        [
          input.tenantId,
          input.documentId,
          nextVersion,
          blobKey,
          written.sha256,
          written.sizeBytes,
          input.userId,
          now,
        ],
      )
      await audit(client, input.tenantId, input.userId, 'document.update', 'document', input.documentId, {
        version: nextVersion,
      })
    })

    const document = await this.getDocument(input.tenantId, input.documentId)
    if (!document) throw new NotFoundError('document not found')
    return {
      document,
      version: {
        documentId: input.documentId,
        version: nextVersion,
        sizeBytes: written.sizeBytes,
        sha256: written.sha256,
        createdBy: input.userId,
        createdAt: now.toISOString(),
      },
    }
  }

  async renameDocument(input: {
    tenantId: TenantId
    userId: UserId
    documentId: string
    name: string
  }): Promise<DocumentMeta> {
    assertSafeId(input.tenantId, 'tenant id')
    assertSafeId(input.documentId, 'document id')
    const name = normalizeName(input.name)
    const now = new Date()
    await this.transaction(async (client) => {
      const result = await client.query(
        `UPDATE documents SET name = $1, updated_at = $2
         WHERE tenant_id = $3 AND id = $4 AND deleted_at IS NULL`,
        [name, now, input.tenantId, input.documentId],
      )
      if (!result.rowCount) throw new NotFoundError('document not found')
      await audit(client, input.tenantId, input.userId, 'document.rename', 'document', input.documentId, {
        name,
      })
    })
    const document = await this.getDocument(input.tenantId, input.documentId)
    if (!document) throw new NotFoundError('document not found')
    return document
  }

  async softDelete(input: {
    tenantId: TenantId
    userId: UserId
    documentId: string
  }): Promise<void> {
    assertSafeId(input.tenantId, 'tenant id')
    assertSafeId(input.documentId, 'document id')
    const now = new Date()
    await this.transaction(async (client) => {
      const result = await client.query(
        `UPDATE documents SET deleted_at = $1, updated_at = $1
         WHERE tenant_id = $2 AND id = $3 AND deleted_at IS NULL`,
        [now, input.tenantId, input.documentId],
      )
      if (!result.rowCount) throw new NotFoundError('document not found')
      await audit(client, input.tenantId, input.userId, 'document.delete', 'document', input.documentId)
    })
  }

  async listAudit(tenantId: TenantId, limit = 50): Promise<AuditEntry[]> {
    const { rows } = await this.pool.query<{
      actor_id: string
      action: string
      target_id: string
      detail: unknown
      created_at: Date
    }>(
      `SELECT actor_id, action, target_id, detail, created_at
       FROM audit_logs WHERE tenant_id = $1 ORDER BY id DESC LIMIT $2`,
      [tenantId, Math.min(Math.max(limit, 1), 500)],
    )
    return rows.map((row) => ({
      actorId: row.actor_id,
      action: row.action,
      targetId: row.target_id,
      detail: row.detail ? JSON.stringify(row.detail) : null,
      createdAt: iso(row.created_at),
    }))
  }

  async close(): Promise<void> {
    await this.pool.end()
  }

  private async getDocumentRow(
    tenantId: string,
    documentId: string,
  ): Promise<PgDocumentRow | undefined> {
    const { rows } = await this.pool.query<PgDocumentRow>(
      `SELECT d.*, v.sha256, v.size_bytes
       FROM documents d
       JOIN document_versions v
         ON v.document_id = d.id AND v.version = d.current_version
       WHERE d.tenant_id = $1 AND d.id = $2`,
      [tenantId, documentId],
    )
    return rows[0]
  }

  private async transaction<T>(fn: (client: PoolClient) => Promise<T>): Promise<T> {
    const client = await this.pool.connect()
    try {
      await client.query('BEGIN')
      const result = await fn(client)
      await client.query('COMMIT')
      return result
    } catch (err) {
      await client.query('ROLLBACK')
      throw err
    } finally {
      client.release()
    }
  }
}

async function audit(
  client: PoolClient,
  tenantId: string,
  actorId: string,
  action: string,
  targetType: string,
  targetId: string,
  detail?: Record<string, unknown>,
): Promise<void> {
  await client.query(
    `INSERT INTO audit_logs
       (tenant_id, actor_id, action, target_type, target_id, detail, created_at)
     VALUES ($1, $2, $3, $4, $5, $6, $7)`,
    [tenantId, actorId, action, targetType, targetId, detail ?? null, new Date()],
  )
}

function iso(value: Date | string): string {
  return value instanceof Date ? value.toISOString() : new Date(value).toISOString()
}

function toDocumentMeta(row: PgDocumentRow): DocumentMeta {
  return {
    id: row.id,
    tenantId: row.tenant_id,
    name: row.name,
    mime: row.mime,
    version: Number(row.current_version),
    sizeBytes: Number(row.size_bytes),
    sha256: row.sha256,
    createdBy: row.created_by,
    createdAt: iso(row.created_at),
    updatedAt: iso(row.updated_at),
  }
}

function toVersionMeta(row: PgVersionRow): DocumentVersionMeta {
  return {
    documentId: row.document_id,
    version: Number(row.version),
    sizeBytes: Number(row.size_bytes),
    sha256: row.sha256,
    createdBy: row.created_by,
    createdAt: iso(row.created_at),
  }
}
