import { mkdirSync } from 'node:fs'
import { dirname } from 'node:path'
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

interface Row {
  [key: string]: unknown
}

const DDL = `
CREATE TABLE IF NOT EXISTS schema_migrations (
  version INTEGER PRIMARY KEY,
  applied_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS tenants (
  id TEXT PRIMARY KEY,
  created_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS users (
  id TEXT PRIMARY KEY,
  created_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS memberships (
  tenant_id TEXT NOT NULL,
  user_id TEXT NOT NULL,
  role TEXT NOT NULL,
  created_at TEXT NOT NULL,
  PRIMARY KEY (tenant_id, user_id)
);
CREATE TABLE IF NOT EXISTS documents (
  id TEXT PRIMARY KEY,
  tenant_id TEXT NOT NULL,
  name TEXT NOT NULL,
  mime TEXT NOT NULL,
  version INTEGER NOT NULL,
  size_bytes INTEGER NOT NULL,
  sha256 TEXT NOT NULL,
  created_by TEXT NOT NULL,
  created_at TEXT NOT NULL,
  updated_at TEXT NOT NULL,
  deleted_at TEXT
);
CREATE INDEX IF NOT EXISTS idx_documents_page
  ON documents (tenant_id, updated_at DESC, id DESC);
CREATE TABLE IF NOT EXISTS document_versions (
  document_id TEXT NOT NULL,
  version INTEGER NOT NULL,
  size_bytes INTEGER NOT NULL,
  sha256 TEXT NOT NULL,
  created_by TEXT NOT NULL,
  created_at TEXT NOT NULL,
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
  created_at TEXT NOT NULL
);
CREATE INDEX IF NOT EXISTS idx_audit_tenant ON audit_logs (tenant_id, created_at DESC);
`

/**
 * SQLite driver for single-node deployments (`DB_DRIVER=sqlite`). Imported
 * dynamically so a Node runtime without `node:sqlite` never loads it.
 */
export class SqliteDocumentStore implements DocumentRepository {
  private readonly db: import('node:sqlite').DatabaseSync
  private readonly blobs: BlobStore

  constructor(filename: string, blobs: BlobStore) {
    // eslint-disable-next-line @typescript-eslint/no-require-imports
    const sqlite = process.getBuiltinModule('node:sqlite') as typeof import('node:sqlite')
    if (filename !== ':memory:') mkdirSync(dirname(filename), { recursive: true })
    this.db = new sqlite.DatabaseSync(filename)
    this.db.exec('PRAGMA journal_mode = WAL; PRAGMA foreign_keys = ON; PRAGMA busy_timeout = 5000;')
    this.blobs = blobs
  }

  async migrate(): Promise<void> {
    this.db.exec(DDL)
    this.db
      .prepare('INSERT OR IGNORE INTO schema_migrations (version, applied_at) VALUES (?, ?)')
      .run(1, nowIso())
  }

  async close(): Promise<void> {
    this.db.close()
  }

  async ensurePrincipal(tenantId: string, userId: string, role: DocRole = 'owner'): Promise<void> {
    const at = nowIso()
    this.db.prepare('INSERT OR IGNORE INTO tenants (id, created_at) VALUES (?, ?)').run(tenantId, at)
    this.db.prepare('INSERT OR IGNORE INTO users (id, created_at) VALUES (?, ?)').run(userId, at)
    this.db
      .prepare(
        'INSERT OR IGNORE INTO memberships (tenant_id, user_id, role, created_at) VALUES (?, ?, ?, ?)',
      )
      .run(tenantId, userId, role, at)
  }

  async roleOf(tenantId: string, userId: string): Promise<DocRole | null> {
    const row = this.db
      .prepare('SELECT role FROM memberships WHERE tenant_id = ? AND user_id = ?')
      .get(tenantId, userId) as Row | undefined
    return (row?.role as DocRole | undefined) ?? null
  }

  async createDocument(input: CreateDocumentInput): Promise<DocumentMeta> {
    const id = newId('doc')
    const at = nowIso()
    const name = normalizeName(input.name)
    const mime = normalizeMime(input.mime)
    const sha256 = sha256Hex(input.bytes)
    const blobKey = blobKeyFor(input.tenantId, id, 1)
    await this.blobs.write(blobKey, input.bytes)
    this.db.exec('BEGIN IMMEDIATE')
    try {
      this.db
        .prepare(
          `INSERT INTO documents
             (id, tenant_id, name, mime, version, size_bytes, sha256, created_by, created_at, updated_at, deleted_at)
           VALUES (?, ?, ?, ?, 1, ?, ?, ?, ?, ?, NULL)`,
        )
        .run(id, input.tenantId, name, mime, input.bytes.byteLength, sha256, input.userId, at, at)
      this.insertVersion(id, 1, input.bytes.byteLength, sha256, input.userId, at, blobKey, name, mime)
      this.audit(input.tenantId, input.userId, 'document.create', id, null)
      this.db.exec('COMMIT')
    } catch (error) {
      this.db.exec('ROLLBACK')
      throw error
    }
    return this.getDocument(input.tenantId, id)
  }

  async listDocuments(
    tenantId: string,
    options: ListOptions = {},
  ): Promise<{ documents: DocumentMeta[]; nextCursor: string | null }> {
    const limit = clampLimit(options.limit)
    const cursor = decodeCursor(options.cursor)
    const rows = (
      cursor
        ? this.db
            .prepare(
              `SELECT * FROM documents
                WHERE tenant_id = ? AND deleted_at IS NULL
                  AND (updated_at < ? OR (updated_at = ? AND id < ?))
                ORDER BY updated_at DESC, id DESC LIMIT ?`,
            )
            .all(tenantId, cursor.updatedAt, cursor.updatedAt, cursor.id, limit + 1)
        : this.db
            .prepare(
              `SELECT * FROM documents
                WHERE tenant_id = ? AND deleted_at IS NULL
                ORDER BY updated_at DESC, id DESC LIMIT ?`,
            )
            .all(tenantId, limit + 1)
    ) as Row[]
    const page = rows.slice(0, limit)
    const last = page[page.length - 1]
    return {
      documents: page.map(rowToMeta),
      nextCursor:
        rows.length > limit && last ? encodeCursor(String(last.updated_at), String(last.id)) : null,
    }
  }

  async getDocument(tenantId: string, documentId: string): Promise<DocumentMeta> {
    assertSafeId(documentId, 'documentId')
    const row = this.db
      .prepare('SELECT * FROM documents WHERE id = ? AND tenant_id = ? AND deleted_at IS NULL')
      .get(documentId, tenantId) as Row | undefined
    if (!row) throw notFound('document not found')
    return rowToMeta(row)
  }

  async getVersion(
    tenantId: string,
    documentId: string,
    version?: number,
  ): Promise<DocumentVersionRef> {
    const doc = await this.getDocument(tenantId, documentId)
    const wanted = version ?? doc.version
    const row = this.db
      .prepare('SELECT * FROM document_versions WHERE document_id = ? AND version = ?')
      .get(documentId, wanted) as Row | undefined
    if (!row) throw notFound('document version not found')
    return {
      meta: {
        documentId,
        version: Number(row.version),
        sizeBytes: Number(row.size_bytes),
        sha256: String(row.sha256),
        createdBy: String(row.created_by),
        createdAt: String(row.created_at),
      },
      name: String(row.name),
      mime: String(row.mime),
      blobKey: String(row.blob_key),
    }
  }

  async listVersions(tenantId: string, documentId: string): Promise<DocumentVersionMeta[]> {
    await this.getDocument(tenantId, documentId)
    const rows = this.db
      .prepare('SELECT * FROM document_versions WHERE document_id = ? ORDER BY version DESC')
      .all(documentId) as Row[]
    return rows.map((row) => ({
      documentId,
      version: Number(row.version),
      sizeBytes: Number(row.size_bytes),
      sha256: String(row.sha256),
      createdBy: String(row.created_by),
      createdAt: String(row.created_at),
    }))
  }

  async putContent(input: PutContentInput): Promise<DocumentMeta> {
    const doc = await this.getDocument(input.tenantId, input.documentId)
    if (doc.version !== input.ifMatch) throw new VersionConflictError(doc.version)
    const next = doc.version + 1
    const at = nowIso()
    const mime = input.mime ? normalizeMime(input.mime) : doc.mime
    const sha256 = sha256Hex(input.bytes)
    const blobKey = blobKeyFor(input.tenantId, doc.id, next)
    await this.blobs.write(blobKey, input.bytes)
    this.db.exec('BEGIN IMMEDIATE')
    try {
      const result = this.db
        .prepare(
          `UPDATE documents SET version = ?, size_bytes = ?, sha256 = ?, mime = ?, updated_at = ?
            WHERE id = ? AND tenant_id = ? AND version = ? AND deleted_at IS NULL`,
        )
        .run(next, input.bytes.byteLength, sha256, mime, at, doc.id, input.tenantId, input.ifMatch)
      if (Number(result.changes) === 0) {
        this.db.exec('ROLLBACK')
        const current = await this.getDocument(input.tenantId, doc.id)
        throw new VersionConflictError(current.version)
      }
      this.insertVersion(
        doc.id,
        next,
        input.bytes.byteLength,
        sha256,
        input.userId,
        at,
        blobKey,
        doc.name,
        mime,
      )
      this.audit(input.tenantId, input.userId, 'document.update', doc.id, `v${next}`)
      this.db.exec('COMMIT')
    } catch (error) {
      if (!(error instanceof VersionConflictError)) this.db.exec('ROLLBACK')
      throw error
    }
    return this.getDocument(input.tenantId, doc.id)
  }

  async renameDocument(input: RenameInput): Promise<DocumentMeta> {
    await this.getDocument(input.tenantId, input.documentId)
    const name = normalizeName(input.name)
    this.db
      .prepare('UPDATE documents SET name = ?, updated_at = ? WHERE id = ? AND tenant_id = ?')
      .run(name, nowIso(), input.documentId, input.tenantId)
    this.audit(input.tenantId, input.userId, 'document.rename', input.documentId, name)
    return this.getDocument(input.tenantId, input.documentId)
  }

  async softDelete(input: {
    tenantId: string
    userId: string
    documentId: string
  }): Promise<void> {
    await this.getDocument(input.tenantId, input.documentId)
    this.db
      .prepare('UPDATE documents SET deleted_at = ? WHERE id = ? AND tenant_id = ?')
      .run(nowIso(), input.documentId, input.tenantId)
    this.audit(input.tenantId, input.userId, 'document.delete', input.documentId, null)
  }

  async listAudit(tenantId: string, limit = 50): Promise<AuditEntry[]> {
    const rows = this.db
      .prepare('SELECT * FROM audit_logs WHERE tenant_id = ? ORDER BY created_at DESC LIMIT ?')
      .all(tenantId, clampLimit(limit)) as Row[]
    return rows.map((row) => ({
      id: String(row.id),
      tenantId: String(row.tenant_id),
      userId: String(row.user_id),
      action: String(row.action),
      documentId: row.document_id ? String(row.document_id) : null,
      detail: row.detail ? String(row.detail) : null,
      createdAt: String(row.created_at),
    }))
  }

  private insertVersion(
    documentId: string,
    version: number,
    sizeBytes: number,
    sha256: string,
    userId: string,
    createdAt: string,
    blobKey: string,
    name: string,
    mime: string,
  ): void {
    this.db
      .prepare(
        `INSERT INTO document_versions
           (document_id, version, size_bytes, sha256, created_by, created_at, blob_key, name, mime)
         VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)`,
      )
      .run(documentId, version, sizeBytes, sha256, userId, createdAt, blobKey, name, mime)
  }

  private audit(
    tenantId: string,
    userId: string,
    action: string,
    documentId: string | null,
    detail: string | null,
  ): void {
    this.db
      .prepare(
        `INSERT INTO audit_logs (id, tenant_id, user_id, action, document_id, detail, created_at)
         VALUES (?, ?, ?, ?, ?, ?, ?)`,
      )
      .run(newId('aud'), tenantId, userId, action, documentId, detail, nowIso())
  }
}

/** Alias kept so callers can treat the SQLite driver as the default store. */
export { SqliteDocumentStore as DocumentStore }

function rowToMeta(row: Row): DocumentMeta {
  return {
    id: String(row.id),
    tenantId: String(row.tenant_id),
    name: String(row.name),
    mime: String(row.mime),
    version: Number(row.version),
    sizeBytes: Number(row.size_bytes),
    sha256: String(row.sha256),
    createdBy: String(row.created_by),
    createdAt: String(row.created_at),
    updatedAt: String(row.updated_at),
  }
}
