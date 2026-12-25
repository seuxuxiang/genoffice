import type { DocRole, DocumentMeta, DocumentVersionMeta } from '@genoffice/host-contract'
import { blobKeyFor, type BlobStore } from './blob-store.js'
import { notFound, VersionConflictError } from './errors.js'
import { assertSafeId } from './ids.js'
import type {
  AuditEntry,
  CreateDocumentInput,
  DocumentRepository,
  DocumentVersionRef,
  ListOptions,
  PutContentInput,
  RenameInput,
} from './repository.js'
import {
  clampLimit,
  decodeCursor,
  encodeCursor,
  newId,
  normalizeMime,
  normalizeName,
  nowIso,
  sha256Hex,
} from './store-utils.js'

const DDL = `
CREATE TABLE IF NOT EXISTS schema_migrations (
  version INTEGER PRIMARY KEY,
  applied_at TIMESTAMPTZ NOT NULL
);
CREATE TABLE IF NOT EXISTS tenants (
  id TEXT PRIMARY KEY,
  created_at TIMESTAMPTZ NOT NULL
);
CREATE TABLE IF NOT EXISTS users (
  id TEXT PRIMARY KEY,
  created_at TIMESTAMPTZ NOT NULL
);
CREATE TABLE IF NOT EXISTS memberships (
  tenant_id TEXT NOT NULL,
  user_id TEXT NOT NULL,
  role TEXT NOT NULL,
  created_at TIMESTAMPTZ NOT NULL,
  PRIMARY KEY (tenant_id, user_id)
);
CREATE TABLE IF NOT EXISTS documents (
  id TEXT PRIMARY KEY,
  tenant_id TEXT NOT NULL,
  name TEXT NOT NULL,
  mime TEXT NOT NULL,
  version INTEGER NOT NULL,
  size_bytes BIGINT NOT NULL,
  sha256 TEXT NOT NULL,
  created_by TEXT NOT NULL,
  created_at TIMESTAMPTZ NOT NULL,
  updated_at TIMESTAMPTZ NOT NULL,
  deleted_at TIMESTAMPTZ
);
CREATE INDEX IF NOT EXISTS idx_documents_page
  ON documents (tenant_id, updated_at DESC, id DESC);
CREATE TABLE IF NOT EXISTS document_versions (
  document_id TEXT NOT NULL,
  version INTEGER NOT NULL,
  size_bytes BIGINT NOT NULL,
  sha256 TEXT NOT NULL,
  created_by TEXT NOT NULL,
  created_at TIMESTAMPTZ NOT NULL,
  blob_key TEXT NOT NULL,
  name TEXT NOT NULL,
  mime TEXT NOT NULL,
  PRIMARY KEY (document_id, version)
);
CREATE TABLE IF NOT EXISTS audit_logs (
  id TEXT PRIMARY KEY,
  tenant_id TEXT NOT NULL,
  user_id TEXT NOT NULL,
  action TEXT NOT NULL,
  document_id TEXT,
  detail TEXT,
  created_at TIMESTAMPTZ NOT NULL
);
CREATE INDEX IF NOT EXISTS idx_audit_tenant ON audit_logs (tenant_id, created_at DESC);
`

interface PgPool {
  query<T = unknown>(text: string, values?: unknown[]): Promise<{ rows: T[] }>
  end(): Promise<void>
}

interface Client {
  query<T = unknown>(text: string, values?: unknown[]): Promise<{ rows: T[] }>
  release(): void
}

interface PgPoolConstructor {
  new (options: { connectionString: string; max?: number }): PgPool & {
    connect(): Promise<Client>
  }
}

/** `pg` is optional: only a `DB_DRIVER=postgres` deployment installs it. */
async function loadPg(): Promise<PgPoolConstructor> {
  const specifier = 'pg'
  const loaded = (await import(specifier)) as { default?: { Pool: PgPoolConstructor }; Pool?: PgPoolConstructor }
  const Pool = loaded.Pool ?? loaded.default?.Pool
  if (!Pool) throw new Error('pg is not installed; run `npm install pg` for DB_DRIVER=postgres')
  return Pool
}

export class PostgresDocumentStore implements DocumentRepository {
  private constructor(
    private readonly pool: PgPool & { connect(): Promise<Client> },
    private readonly blobs: BlobStore,
  ) {}

  static async create(connectionString: string, blobs: BlobStore): Promise<PostgresDocumentStore> {
    const Pool = await loadPg()
    return new PostgresDocumentStore(new Pool({ connectionString, max: 10 }), blobs)
  }

  async migrate(): Promise<void> {
    await this.pool.query(DDL)
    await this.pool.query(
      'INSERT INTO schema_migrations (version, applied_at) VALUES ($1, $2) ON CONFLICT DO NOTHING',
      [1, nowIso()],
    )
  }

  async close(): Promise<void> {
    await this.pool.end()
  }

  async ensurePrincipal(tenantId: string, userId: string, role: DocRole = 'owner'): Promise<void> {
    const at = nowIso()
    await this.pool.query('INSERT INTO tenants (id, created_at) VALUES ($1, $2) ON CONFLICT DO NOTHING', [tenantId, at])
    await this.pool.query('INSERT INTO users (id, created_at) VALUES ($1, $2) ON CONFLICT DO NOTHING', [userId, at])
    await this.pool.query(
      `INSERT INTO memberships (tenant_id, user_id, role, created_at) VALUES ($1, $2, $3, $4)
       ON CONFLICT (tenant_id, user_id) DO NOTHING`,
      [tenantId, userId, role, at],
    )
  }

  async roleOf(tenantId: string, userId: string): Promise<DocRole | null> {
    const { rows } = await this.pool.query<{ role: DocRole }>(
      'SELECT role FROM memberships WHERE tenant_id = $1 AND user_id = $2',
      [tenantId, userId],
    )
    return rows[0]?.role ?? null
  }

  async createDocument(input: CreateDocumentInput): Promise<DocumentMeta> {
    const id = newId('doc')
    const at = nowIso()
    const name = normalizeName(input.name)
    const mime = normalizeMime(input.mime)
    const sha256 = sha256Hex(input.bytes)
    const blobKey = blobKeyFor(input.tenantId, id, 1)
    await this.blobs.write(blobKey, input.bytes)
    const client = await this.pool.connect()
    try {
      await client.query('BEGIN')
      const { rows } = await client.query(
        `INSERT INTO documents
           (id, tenant_id, name, mime, version, size_bytes, sha256, created_by, created_at, updated_at)
         VALUES ($1, $2, $3, $4, 1, $5, $6, $7, $8, $8)
         RETURNING *`,
        [id, input.tenantId, name, mime, input.bytes.byteLength, sha256, input.userId, at],
      )
      await this.insertVersion(
        client,
        id,
        1,
        input.bytes.byteLength,
        sha256,
        input.userId,
        at,
        blobKey,
        name,
        mime,
      )
      await this.audit(client, input.tenantId, input.userId, 'document.create', id, null)
      await client.query('COMMIT')
      return rowToMeta(rows[0] as Record<string, unknown>)
    } catch (error) {
      await client.query('ROLLBACK')
      throw error
    } finally {
      client.release()
    }
  }

  async listDocuments(
    tenantId: string,
    options: ListOptions = {},
  ): Promise<{ documents: DocumentMeta[]; nextCursor: string | null }> {
    const limit = clampLimit(options.limit)
    const cursor = decodeCursor(options.cursor)
    const { rows } = cursor
      ? await this.pool.query<Record<string, unknown>>(
          `SELECT * FROM documents
            WHERE tenant_id = $1 AND deleted_at IS NULL
              AND (updated_at < $2 OR (updated_at = $2 AND id < $3))
            ORDER BY updated_at DESC, id DESC LIMIT $4`,
          [tenantId, new Date(cursor.updatedAt), cursor.id, limit + 1],
        )
      : await this.pool.query<Record<string, unknown>>(
          `SELECT * FROM documents
            WHERE tenant_id = $1 AND deleted_at IS NULL
            ORDER BY updated_at DESC, id DESC LIMIT $2`,
          [tenantId, limit + 1],
        )
    const page = rows.slice(0, limit)
    const last = page[page.length - 1]
    return {
      documents: page.map(rowToMeta),
      nextCursor:
        rows.length > limit && last ? encodeCursor(isoOf(last.updated_at), String(last.id)) : null,
    }
  }

  async getDocument(tenantId: string, documentId: string): Promise<DocumentMeta> {
    assertSafeId(documentId, 'documentId')
    const { rows } = await this.pool.query<Record<string, unknown>>(
      'SELECT * FROM documents WHERE id = $1 AND tenant_id = $2 AND deleted_at IS NULL',
      [documentId, tenantId],
    )
    if (!rows[0]) throw notFound('document not found')
    return rowToMeta(rows[0])
  }

  async getVersion(
    tenantId: string,
    documentId: string,
    version?: number,
  ): Promise<DocumentVersionRef> {
    const doc = await this.getDocument(tenantId, documentId)
    const wanted = version ?? doc.version
    const { rows } = await this.pool.query<Record<string, unknown>>(
      'SELECT * FROM document_versions WHERE document_id = $1 AND version = $2',
      [documentId, wanted],
    )
    const row = rows[0]
    if (!row) throw notFound('document version not found')
    return {
      meta: {
        documentId,
        version: Number(row.version),
        sizeBytes: Number(row.size_bytes),
        sha256: String(row.sha256),
        createdBy: String(row.created_by),
        createdAt: isoOf(row.created_at),
      },
      name: String(row.name),
      mime: String(row.mime),
      blobKey: String(row.blob_key),
    }
  }

  async listVersions(tenantId: string, documentId: string): Promise<DocumentVersionMeta[]> {
    await this.getDocument(tenantId, documentId)
    const { rows } = await this.pool.query<Record<string, unknown>>(
      'SELECT * FROM document_versions WHERE document_id = $1 ORDER BY version DESC',
      [documentId],
    )
    return rows.map((row) => ({
      documentId,
      version: Number(row.version),
      sizeBytes: Number(row.size_bytes),
      sha256: String(row.sha256),
      createdBy: String(row.created_by),
      createdAt: isoOf(row.created_at),
    }))
  }

  async putContent(input: PutContentInput): Promise<DocumentMeta> {
    const doc = await this.getDocument(input.tenantId, input.documentId)
    const next = doc.version + 1
    const at = nowIso()
    const mime = input.mime ? normalizeMime(input.mime) : doc.mime
    const sha256 = sha256Hex(input.bytes)
    const blobKey = blobKeyFor(input.tenantId, doc.id, next)
    const client = await this.pool.connect()
    try {
      await client.query('BEGIN')
      const { rows } = await client.query<Record<string, unknown>>(
        `SELECT version FROM documents
          WHERE id = $1 AND tenant_id = $2 AND deleted_at IS NULL FOR UPDATE`,
        [doc.id, input.tenantId],
      )
      const current = rows[0] ? Number(rows[0].version) : 0
      if (current !== input.ifMatch) throw new VersionConflictError(current || doc.version)
      await this.blobs.write(blobKey, input.bytes)
      const updated = await client.query<Record<string, unknown>>(
        `UPDATE documents
            SET version = $1, size_bytes = $2, sha256 = $3, mime = $4, updated_at = $5
          WHERE id = $6 AND tenant_id = $7
          RETURNING *`,
        [next, input.bytes.byteLength, sha256, mime, at, doc.id, input.tenantId],
      )
      await this.insertVersion(
        client,
        doc.id,
        next,
        input.bytes.byteLength,
        sha256,
        input.userId,
        at,
        blobKey,
        String(updated.rows[0]?.name ?? doc.name),
        mime,
      )
      await this.audit(client, input.tenantId, input.userId, 'document.update', doc.id, `v${next}`)
      await client.query('COMMIT')
      return rowToMeta(updated.rows[0] as Record<string, unknown>)
    } catch (error) {
      await client.query('ROLLBACK')
      throw error
    } finally {
      client.release()
    }
  }

  async renameDocument(input: RenameInput): Promise<DocumentMeta> {
    const name = normalizeName(input.name)
    const { rows } = await this.pool.query<Record<string, unknown>>(
      `UPDATE documents SET name = $1, updated_at = $2
        WHERE id = $3 AND tenant_id = $4 AND deleted_at IS NULL RETURNING *`,
      [name, nowIso(), input.documentId, input.tenantId],
    )
    if (!rows[0]) throw notFound('document not found')
    await this.audit(this.pool, input.tenantId, input.userId, 'document.rename', input.documentId, name)
    return rowToMeta(rows[0])
  }

  async softDelete(input: {
    tenantId: string
    userId: string
    documentId: string
  }): Promise<void> {
    const { rows } = await this.pool.query(
      `UPDATE documents SET deleted_at = $1
        WHERE id = $2 AND tenant_id = $3 AND deleted_at IS NULL RETURNING id`,
      [nowIso(), input.documentId, input.tenantId],
    )
    if (rows.length === 0) throw notFound('document not found')
    await this.audit(this.pool, input.tenantId, input.userId, 'document.delete', input.documentId, null)
  }

  async listAudit(tenantId: string, limit = 50): Promise<AuditEntry[]> {
    const { rows } = await this.pool.query<Record<string, unknown>>(
      'SELECT * FROM audit_logs WHERE tenant_id = $1 ORDER BY created_at DESC LIMIT $2',
      [tenantId, clampLimit(limit)],
    )
    return rows.map((row) => ({
      id: String(row.id),
      tenantId: String(row.tenant_id),
      userId: String(row.user_id),
      action: String(row.action),
      documentId: row.document_id ? String(row.document_id) : null,
      detail: row.detail ? String(row.detail) : null,
      createdAt: isoOf(row.created_at),
    }))
  }

  private async insertVersion(
    query: Pick<PgPool, 'query'>,
    documentId: string,
    version: number,
    sizeBytes: number,
    sha256: string,
    userId: string,
    createdAt: string,
    blobKey: string,
    name: string,
    mime: string,
  ): Promise<void> {
    await query.query(
      `INSERT INTO document_versions
         (document_id, version, size_bytes, sha256, created_by, created_at, blob_key, name, mime)
       VALUES ($1, $2, $3, $4, $5, $6, $7, $8, $9)`,
      [documentId, version, sizeBytes, sha256, userId, createdAt, blobKey, name, mime],
    )
  }

  private async audit(
    query: Pick<PgPool, 'query'>,
    tenantId: string,
    userId: string,
    action: string,
    documentId: string | null,
    detail: string | null,
  ): Promise<void> {
    await query.query(
      `INSERT INTO audit_logs (id, tenant_id, user_id, action, document_id, detail, created_at)
       VALUES ($1, $2, $3, $4, $5, $6, $7)`,
      [newId('aud'), tenantId, userId, action, documentId, detail, nowIso()],
    )
  }
}

function rowToMeta(row: Record<string, unknown>): DocumentMeta {
  return {
    id: String(row.id),
    tenantId: String(row.tenant_id),
    name: String(row.name),
    mime: String(row.mime),
    version: Number(row.version),
    sizeBytes: Number(row.size_bytes),
    sha256: String(row.sha256),
    createdBy: String(row.created_by),
    createdAt: isoOf(row.created_at),
    updatedAt: isoOf(row.updated_at),
  }
}

function isoOf(value: unknown): string {
  return value instanceof Date ? value.toISOString() : String(value)
}
