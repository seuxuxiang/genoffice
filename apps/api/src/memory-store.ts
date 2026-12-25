import type { DocRole, DocumentMeta, DocumentVersionMeta } from '@genoffice/host-contract'
import type { BlobStore } from './blob-store.js'
import { blobKeyFor } from './blob-store.js'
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

interface MemoryDocument extends DocumentMeta {
  deletedAt: string | null
}

interface MemoryVersion extends DocumentVersionMeta {
  name: string
  mime: string
  blobKey: string
}

/**
 * In-memory driver: no external services, so a FunctionWeb deployment can boot
 * with nothing but the source. Data is per process and lost on restart.
 */
export class MemoryDocumentStore implements DocumentRepository {
  private readonly documents = new Map<string, MemoryDocument>()
  private readonly versions = new Map<string, MemoryVersion[]>()
  private readonly memberships = new Map<string, DocRole>()
  private readonly audit: AuditEntry[] = []
  private readonly blobs: BlobStore

  constructor(blobs?: BlobStore) {
    this.blobs = blobs ?? new MemoryBlobStore()
  }

  async migrate(): Promise<void> {}

  async close(): Promise<void> {}

  async ensurePrincipal(tenantId: string, userId: string, role: DocRole = 'owner'): Promise<void> {
    const key = membershipKey(tenantId, userId)
    if (!this.memberships.has(key)) this.memberships.set(key, role)
  }

  async roleOf(tenantId: string, userId: string): Promise<DocRole | null> {
    return this.memberships.get(membershipKey(tenantId, userId)) ?? null
  }

  async createDocument(input: CreateDocumentInput): Promise<DocumentMeta> {
    const id = newId('doc')
    const at = nowIso()
    const meta: MemoryDocument = {
      id,
      tenantId: input.tenantId,
      name: normalizeName(input.name),
      mime: normalizeMime(input.mime),
      version: 1,
      sizeBytes: input.bytes.byteLength,
      sha256: sha256Hex(input.bytes),
      createdBy: input.userId,
      createdAt: at,
      updatedAt: at,
      deletedAt: null,
    }
    const blobKey = blobKeyFor(input.tenantId, id, 1)
    await this.blobs.write(blobKey, input.bytes)
    this.documents.set(id, meta)
    this.versions.set(id, [
      {
        documentId: id,
        version: 1,
        sizeBytes: meta.sizeBytes,
        sha256: meta.sha256,
        createdBy: input.userId,
        createdAt: at,
        name: meta.name,
        mime: meta.mime,
        blobKey,
      },
    ])
    this.record(input.tenantId, input.userId, 'document.create', id, null)
    return toMeta(meta)
  }

  async listDocuments(
    tenantId: string,
    options: ListOptions = {},
  ): Promise<{ documents: DocumentMeta[]; nextCursor: string | null }> {
    const limit = clampLimit(options.limit)
    const cursor = decodeCursor(options.cursor)
    const rows = [...this.documents.values()]
      .filter((doc) => doc.tenantId === tenantId && !doc.deletedAt)
      .filter((doc) => !cursor || afterCursor(doc, cursor))
      .sort((a, b) => (a.updatedAt === b.updatedAt ? compare(b.id, a.id) : compare(b.updatedAt, a.updatedAt)))
    const page = rows.slice(0, limit)
    const next = rows.length > limit ? encodeCursor(page[page.length - 1]!.updatedAt, page[page.length - 1]!.id) : null
    return { documents: page.map(toMeta), nextCursor: next }
  }

  async getDocument(tenantId: string, documentId: string): Promise<DocumentMeta> {
    return toMeta(this.require(tenantId, documentId))
  }

  async getVersion(
    tenantId: string,
    documentId: string,
    version?: number,
  ): Promise<DocumentVersionRef> {
    const doc = this.require(tenantId, documentId)
    const wanted = version ?? doc.version
    const found = this.versions.get(doc.id)?.find((entry) => entry.version === wanted)
    if (!found) throw notFound('document version not found')
    return {
      meta: {
        documentId: found.documentId,
        version: found.version,
        sizeBytes: found.sizeBytes,
        sha256: found.sha256,
        createdBy: found.createdBy,
        createdAt: found.createdAt,
      },
      name: found.name,
      mime: found.mime,
      blobKey: found.blobKey,
    }
  }

  async listVersions(tenantId: string, documentId: string): Promise<DocumentVersionMeta[]> {
    const doc = this.require(tenantId, documentId)
    return (this.versions.get(doc.id) ?? [])
      .slice()
      .sort((a, b) => b.version - a.version)
      .map((entry) => ({
        documentId: entry.documentId,
        version: entry.version,
        sizeBytes: entry.sizeBytes,
        sha256: entry.sha256,
        createdBy: entry.createdBy,
        createdAt: entry.createdAt,
      }))
  }

  async putContent(input: PutContentInput): Promise<DocumentMeta> {
    const doc = this.require(input.tenantId, input.documentId)
    if (doc.version !== input.ifMatch) throw new VersionConflictError(doc.version)
    const next = doc.version + 1
    const at = nowIso()
    const mime = input.mime ? normalizeMime(input.mime) : doc.mime
    const blobKey = blobKeyFor(input.tenantId, doc.id, next)
    await this.blobs.write(blobKey, input.bytes)
    const updated: MemoryDocument = {
      ...doc,
      version: next,
      sizeBytes: input.bytes.byteLength,
      sha256: sha256Hex(input.bytes),
      mime,
      updatedAt: at,
    }
    this.documents.set(doc.id, updated)
    this.versions.set(doc.id, [
      ...(this.versions.get(doc.id) ?? []),
      {
        documentId: doc.id,
        version: next,
        sizeBytes: updated.sizeBytes,
        sha256: updated.sha256,
        createdBy: input.userId,
        createdAt: at,
        name: updated.name,
        mime,
        blobKey,
      },
    ])
    this.record(input.tenantId, input.userId, 'document.update', doc.id, `v${next}`)
    return toMeta(updated)
  }

  async renameDocument(input: RenameInput): Promise<DocumentMeta> {
    const doc = this.require(input.tenantId, input.documentId)
    const updated: MemoryDocument = {
      ...doc,
      name: normalizeName(input.name),
      updatedAt: nowIso(),
    }
    this.documents.set(doc.id, updated)
    this.record(input.tenantId, input.userId, 'document.rename', doc.id, updated.name)
    return toMeta(updated)
  }

  async softDelete(input: {
    tenantId: string
    userId: string
    documentId: string
  }): Promise<void> {
    const doc = this.require(input.tenantId, input.documentId)
    this.documents.set(doc.id, { ...doc, deletedAt: nowIso() })
    this.record(input.tenantId, input.userId, 'document.delete', doc.id, null)
  }

  async listAudit(tenantId: string, limit = 50): Promise<AuditEntry[]> {
    return this.audit
      .filter((entry) => entry.tenantId === tenantId)
      .slice(-clampLimit(limit))
      .reverse()
  }

  private require(tenantId: string, documentId: string): MemoryDocument {
    assertSafeId(documentId, 'documentId')
    const doc = this.documents.get(documentId)
    if (!doc || doc.tenantId !== tenantId || doc.deletedAt) throw notFound('document not found')
    return doc
  }

  private record(
    tenantId: string,
    userId: string,
    action: string,
    documentId: string | null,
    detail: string | null,
  ): void {
    this.audit.push({
      id: newId('aud'),
      tenantId,
      userId,
      action,
      documentId,
      detail,
      createdAt: nowIso(),
    })
  }
}

export class MemoryBlobStore implements BlobStore {
  private readonly objects = new Map<string, Uint8Array>()

  async write(key: string, bytes: Uint8Array): Promise<void> {
    this.objects.set(key, new Uint8Array(bytes))
  }

  async read(key: string): Promise<Uint8Array> {
    const found = this.objects.get(key)
    if (!found) throw notFound('document content is missing')
    return found
  }

  async readRange(key: string, start: number, end: number): Promise<Uint8Array> {
    return (await this.read(key)).subarray(start, end)
  }

  async size(key: string): Promise<number> {
    return (await this.read(key)).byteLength
  }

  async remove(key: string): Promise<void> {
    this.objects.delete(key)
  }
}

function membershipKey(tenantId: string, userId: string): string {
  return `${tenantId}\u0000${userId}`
}

function toMeta(doc: MemoryDocument): DocumentMeta {
  const { deletedAt: _deletedAt, ...meta } = doc
  return meta
}

function afterCursor(
  doc: MemoryDocument,
  cursor: { updatedAt: string; id: string },
): boolean {
  if (doc.updatedAt === cursor.updatedAt) return doc.id < cursor.id
  return doc.updatedAt < cursor.updatedAt
}

function compare(a: string, b: string): number {
  return a < b ? -1 : a > b ? 1 : 0
}
