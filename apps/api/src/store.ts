import { randomUUID } from 'node:crypto'
import { mkdirSync } from 'node:fs'
import { dirname } from 'node:path'
import { DatabaseSync } from 'node:sqlite'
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

interface DocumentRow {
  id: string
  tenant_id: string
  name: string
  mime: string
  current_version: number
  deleted_at: string | null
  created_by: string
  created_at: string
  updated_at: string
  /** joined from the current immutable version */
  sha256: string
  size_bytes: number
}

interface VersionRow {
  tenant_id: string
  document_id: string
  version: number
  blob_key: string
  sha256: string
  size_bytes: number
  created_by: string
  created_at: string
}

const MIGRATIONS = [
  {
    version: 1,
    sql: `
      CREATE TABLE IF NOT EXISTS tenants (
        id TEXT PRIMARY KEY,
        name TEXT NOT NULL,
        created_at TEXT NOT NULL
      );

      CREATE TABLE IF NOT EXISTS users (
        id TEXT PRIMARY KEY,
        display_name TEXT NOT NULL,
        created_at TEXT NOT NULL
      );

      CREATE TABLE IF NOT EXISTS memberships (
        tenant_id TEXT NOT NULL,
        user_id TEXT NOT NULL,
        role TEXT NOT NULL CHECK (role IN ('owner', 'admin', 'editor', 'viewer')),
        created_at TEXT NOT NULL,
        PRIMARY KEY (tenant_id, user_id),
        FOREIGN KEY (tenant_id) REFERENCES tenants(id) ON DELETE CASCADE,
        FOREIGN KEY (user_id) REFERENCES users(id) ON DELETE CASCADE
      );

      CREATE TABLE IF NOT EXISTS documents (
        id TEXT PRIMARY KEY,
        tenant_id TEXT NOT NULL,
        name TEXT NOT NULL,
        mime TEXT NOT NULL,
        current_version INTEGER NOT NULL,
        deleted_at TEXT,
        created_by TEXT NOT NULL,
        created_at TEXT NOT NULL,
        updated_at TEXT NOT NULL,
        FOREIGN KEY (tenant_id) REFERENCES tenants(id) ON DELETE CASCADE
      );

      CREATE INDEX IF NOT EXISTS documents_tenant_updated
        ON documents (tenant_id, updated_at DESC, id DESC);

      CREATE TABLE IF NOT EXISTS document_versions (
        tenant_id TEXT NOT NULL,
        document_id TEXT NOT NULL,
        version INTEGER NOT NULL,
        blob_key TEXT NOT NULL,
        sha256 TEXT NOT NULL,
        size_bytes INTEGER NOT NULL,
        created_by TEXT NOT NULL,
        created_at TEXT NOT NULL,
        PRIMARY KEY (document_id, version),
        FOREIGN KEY (document_id) REFERENCES documents(id) ON DELETE CASCADE
      );

      CREATE TABLE IF NOT EXISTS audit_logs (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        tenant_id TEXT NOT NULL,
        actor_id TEXT NOT NULL,
        action TEXT NOT NULL,
        target_type TEXT NOT NULL,
        target_id TEXT NOT NULL,
        detail TEXT,
        created_at TEXT NOT NULL
      );

      CREATE INDEX IF NOT EXISTS audit_tenant_created
        ON audit_logs (tenant_id, created_at DESC);
    `,
  },
]

/**
 * SQLite adapter: local development and single-node deployments.
 *
 * Every public method takes a tenant id; there is no "find by document id only"
 * path, so a forgotten filter cannot cross tenants. Content bytes live in the
 * BlobStore; this class only records immutable versions and the current pointer.
 */
export class SqliteDocumentStore implements DocumentRepository {
  private readonly db: DatabaseSync

  constructor(
    dbPath: string,
    private readonly blobs: BlobStore,
  ) {
    mkdirSync(dirname(dbPath), { recursive: true })
    this.db = new DatabaseSync(dbPath)
    this.db.exec('PRAGMA journal_mode = WAL')
    this.db.exec('PRAGMA foreign_keys = ON')
  }

  async migrate(): Promise<void> {
    this.db.exec(
      'CREATE TABLE IF NOT EXISTS schema_migrations (version INTEGER PRIMARY KEY, applied_at TEXT NOT NULL)',
    )
    const applied = new Set(
      (
        this.db.prepare('SELECT version FROM schema_migrations').all() as unknown as Array<{
          version: number
        }>
      ).map((row) => Number(row.version)),
    )
    for (const migration of MIGRATIONS) {
      if (applied.has(migration.version)) continue
      this.transaction(() => {
        this.db.exec(migration.sql)
        this.db
          .prepare('INSERT INTO schema_migrations (version, applied_at) VALUES (?, ?)')
          .run(migration.version, new Date().toISOString())
      })
    }
  }

  async ensurePrincipal(tenantId: TenantId, userId: UserId, role: DocRole = 'owner'): Promise<void> {
    assertSafeId(tenantId, 'tenant id')
    assertUserId(userId, 'user id')
    const now = new Date().toISOString()
    this.db
      .prepare('INSERT OR IGNORE INTO tenants (id, name, created_at) VALUES (?, ?, ?)')
      .run(tenantId, tenantId, now)
    this.db
      .prepare('INSERT OR IGNORE INTO users (id, display_name, created_at) VALUES (?, ?, ?)')
      .run(userId, userId, now)
    this.db
      .prepare(
        'INSERT OR IGNORE INTO memberships (tenant_id, user_id, role, created_at) VALUES (?, ?, ?, ?)',
      )
      .run(tenantId, userId, role, now)
  }

  async roleOf(tenantId: TenantId, userId: UserId): Promise<DocRole | null> {
    const row = this.db
      .prepare('SELECT role FROM memberships WHERE tenant_id = ? AND user_id = ?')
      .get(tenantId, userId) as { role: DocRole } | undefined
    return row?.role ?? null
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
    const now = new Date().toISOString()

    this.transaction(() => {
      this.db
        .prepare(
          `INSERT INTO documents
             (id, tenant_id, name, mime, current_version, deleted_at, created_by, created_at, updated_at)
           VALUES (?, ?, ?, ?, ?, NULL, ?, ?, ?)`,
        )
        .run(id, input.tenantId, name, mime, version, input.userId, now, now)
      this.db
        .prepare(
          `INSERT INTO document_versions
             (tenant_id, document_id, version, blob_key, sha256, size_bytes, created_by, created_at)
           VALUES (?, ?, ?, ?, ?, ?, ?, ?)`,
        )
        .run(
          input.tenantId,
          id,
          version,
          blobKey,
          written.sha256,
          written.sizeBytes,
          input.userId,
          now,
        )
      this.audit(input.tenantId, input.userId, 'document.create', 'document', id, { name })
    })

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
        createdAt: now,
        updatedAt: now,
      },
      version: {
        documentId: id,
        version,
        sizeBytes: written.sizeBytes,
        sha256: written.sha256,
        createdBy: input.userId,
        createdAt: now,
      },
    }
  }

  async listDocuments(
    tenantId: TenantId,
    options: ListDocumentsOptions = {},
  ): Promise<DocumentListPage> {
    assertSafeId(tenantId, 'tenant id')
    const limit = clampLimit(options.limit)
    const params: Array<string | number> = [tenantId]
    let where = 'd.tenant_id = ? AND d.deleted_at IS NULL'
    if (options.cursor) {
      const cursor = decodeCursor(options.cursor)
      where += ' AND (d.updated_at < ? OR (d.updated_at = ? AND d.id < ?))'
      params.push(cursor.updatedAt, cursor.updatedAt, cursor.id)
    }
    params.push(limit + 1)

    const rows = this.db
      .prepare(
        `SELECT d.*, v.sha256, v.size_bytes
         FROM documents d
         JOIN document_versions v
           ON v.document_id = d.id AND v.version = d.current_version
         WHERE ${where}
         ORDER BY d.updated_at DESC, d.id DESC
         LIMIT ?`,
      )
      .all(...params) as unknown as DocumentRow[]

    const hasMore = rows.length > limit
    const page = hasMore ? rows.slice(0, limit) : rows
    const last = page.at(-1)
    return {
      documents: page.map(toDocumentMeta),
      nextCursor: hasMore && last ? encodeCursor(last.updated_at, last.id) : null,
    }
  }

  async getDocument(tenantId: TenantId, documentId: string): Promise<DocumentMeta | null> {
    assertSafeId(tenantId, 'tenant id')
    assertSafeId(documentId, 'document id')
    const row = this.getDocumentRow(tenantId, documentId)
    return row && !row.deleted_at ? toDocumentMeta(row) : null
  }

  async getVersion(tenantId: TenantId, documentId: string, version?: number): Promise<StoredVersion> {
    assertSafeId(tenantId, 'tenant id')
    assertSafeId(documentId, 'document id')
    const document = this.getDocumentRow(tenantId, documentId)
    if (!document || document.deleted_at) throw new NotFoundError('document not found')
    const wanted = version ?? document.current_version
    if (!Number.isSafeInteger(wanted) || wanted < 1) throw new BadRequestError('invalid version')
    const row = this.db
      .prepare(
        `SELECT * FROM document_versions
         WHERE tenant_id = ? AND document_id = ? AND version = ?`,
      )
      .get(tenantId, documentId, wanted) as unknown as VersionRow | undefined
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
    const document = this.getDocumentRow(tenantId, documentId)
    if (!document || document.deleted_at) throw new NotFoundError('document not found')
    const rows = this.db
      .prepare(
        `SELECT * FROM document_versions
         WHERE tenant_id = ? AND document_id = ?
         ORDER BY version DESC`,
      )
      .all(tenantId, documentId) as unknown as VersionRow[]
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
    const current = this.getDocumentRow(input.tenantId, input.documentId)
    if (!current || current.deleted_at) throw new NotFoundError('document not found')
    if (current.current_version !== input.ifMatch) {
      throw new VersionConflictError(current.current_version)
    }

    const nextVersion = current.current_version + 1
    const blobKey = blobKeyFor(input.tenantId, input.documentId, nextVersion)
    // Writing before the transaction can leave an orphan blob if a concurrent
    // writer wins the version race; blobs are content-addressed and cheap to GC.
    const written = await this.blobs.write(blobKey, input.bytes)
    const now = new Date().toISOString()
    const mime = input.mime ? normalizeMime(input.mime) : current.mime

    this.transaction(() => {
      const fresh = this.getDocumentRow(input.tenantId, input.documentId)
      if (!fresh || fresh.deleted_at) throw new NotFoundError('document not found')
      if (fresh.current_version !== input.ifMatch) {
        throw new VersionConflictError(fresh.current_version)
      }
      this.db
        .prepare(
          `UPDATE documents
           SET current_version = ?, mime = ?, updated_at = ?
           WHERE tenant_id = ? AND id = ?`,
        )
        .run(nextVersion, mime, now, input.tenantId, input.documentId)
      this.db
        .prepare(
          `INSERT INTO document_versions
             (tenant_id, document_id, version, blob_key, sha256, size_bytes, created_by, created_at)
           VALUES (?, ?, ?, ?, ?, ?, ?, ?)`,
        )
        .run(
          input.tenantId,
          input.documentId,
          nextVersion,
          blobKey,
          written.sha256,
          written.sizeBytes,
          input.userId,
          now,
        )
      this.audit(input.tenantId, input.userId, 'document.update', 'document', input.documentId, {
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
        createdAt: now,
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
    const now = new Date().toISOString()
    this.transaction(() => {
      const result = this.db
        .prepare(
          'UPDATE documents SET name = ?, updated_at = ? WHERE tenant_id = ? AND id = ? AND deleted_at IS NULL',
        )
        .run(name, now, input.tenantId, input.documentId)
      if (Number(result.changes) === 0) throw new NotFoundError('document not found')
      this.audit(input.tenantId, input.userId, 'document.rename', 'document', input.documentId, {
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
    const now = new Date().toISOString()
    this.transaction(() => {
      const result = this.db
        .prepare(
          'UPDATE documents SET deleted_at = ?, updated_at = ? WHERE tenant_id = ? AND id = ? AND deleted_at IS NULL',
        )
        .run(now, now, input.tenantId, input.documentId)
      if (Number(result.changes) === 0) throw new NotFoundError('document not found')
      this.audit(input.tenantId, input.userId, 'document.delete', 'document', input.documentId)
    })
  }

  async listAudit(tenantId: TenantId, limit = 50): Promise<AuditEntry[]> {
    const rows = this.db
      .prepare(
        `SELECT actor_id, action, target_id, detail, created_at
         FROM audit_logs WHERE tenant_id = ? ORDER BY id DESC LIMIT ?`,
      )
      .all(tenantId, Math.min(Math.max(limit, 1), 500)) as unknown as Array<{
      actor_id: string
      action: string
      target_id: string
      detail: string | null
      created_at: string
    }>
    return rows.map((row) => ({
      actorId: row.actor_id,
      action: row.action,
      targetId: row.target_id,
      detail: row.detail,
      createdAt: row.created_at,
    }))
  }

  async close(): Promise<void> {
    this.db.close()
  }

  private getDocumentRow(tenantId: string, documentId: string): DocumentRow | undefined {
    return this.db
      .prepare(
        `SELECT d.*, v.sha256, v.size_bytes
         FROM documents d
         JOIN document_versions v
           ON v.document_id = d.id AND v.version = d.current_version
         WHERE d.tenant_id = ? AND d.id = ?`,
      )
      .get(tenantId, documentId) as unknown as DocumentRow | undefined
  }

  private audit(
    tenantId: string,
    actorId: string,
    action: string,
    targetType: string,
    targetId: string,
    detail?: Record<string, unknown>,
  ): void {
    this.db
      .prepare(
        `INSERT INTO audit_logs
           (tenant_id, actor_id, action, target_type, target_id, detail, created_at)
         VALUES (?, ?, ?, ?, ?, ?, ?)`,
      )
      .run(
        tenantId,
        actorId,
        action,
        targetType,
        targetId,
        detail ? JSON.stringify(detail) : null,
        new Date().toISOString(),
      )
  }

  private transaction<T>(fn: () => T): T {
    this.db.exec('BEGIN IMMEDIATE')
    try {
      const result = fn()
      this.db.exec('COMMIT')
      return result
    } catch (err) {
      this.db.exec('ROLLBACK')
      throw err
    }
  }
}

function toDocumentMeta(row: DocumentRow): DocumentMeta {
  return {
    id: row.id,
    tenantId: row.tenant_id,
    name: row.name,
    mime: row.mime,
    version: Number(row.current_version),
    sizeBytes: Number(row.size_bytes),
    sha256: row.sha256,
    createdBy: row.created_by,
    createdAt: row.created_at,
    updatedAt: row.updated_at,
  }
}

function toVersionMeta(row: VersionRow): DocumentVersionMeta {
  return {
    documentId: row.document_id,
    version: Number(row.version),
    sizeBytes: Number(row.size_bytes),
    sha256: row.sha256,
    createdBy: row.created_by,
    createdAt: row.created_at,
  }
}

/** Kept for the local adapter's existing imports; new code should use the interface. */
export { SqliteDocumentStore as DocumentStore }
