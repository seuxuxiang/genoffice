import type { DocumentVersionMeta } from '@genoffice/host-contract'
import {
  matchesQuery,
  pageFrom,
  type DocumentRecord,
  type ListQuery,
  type ListResult,
  type Repository,
  type VersionRecord,
} from './repository'

/** In-process store for tests and for `DB_DRIVER=memory` demos; loses data on exit. */
export class MemoryRepository implements Repository {
  private readonly documents = new Map<string, DocumentRecord>()
  private readonly versions = new Map<string, VersionRecord[]>()

  async init(): Promise<void> {}
  async close(): Promise<void> {}

  async list(tenantId: string, query: ListQuery): Promise<ListResult> {
    const records = [...this.documents.values()]
      .filter((record) => record.tenantId === tenantId && matchesQuery(record, query))
      .sort((a, b) => b.updatedAt - a.updatedAt || (a.id < b.id ? 1 : -1))
    return pageFrom(records, query.limit)
  }

  async get(tenantId: string, id: string): Promise<DocumentRecord | null> {
    const record = this.documents.get(id)
    return record && record.tenantId === tenantId ? record : null
  }

  async create(record: DocumentRecord): Promise<void> {
    if (this.documents.has(record.id)) throw new Error(`document ${record.id} already exists`)
    this.documents.set(record.id, { ...record })
    this.versions.set(record.id, [
      {
        documentId: record.id,
        version: record.version,
        blobKey: record.blobKey,
        sizeBytes: record.sizeBytes,
        createdAt: record.createdAt,
        createdBy: record.ownerId,
      },
    ])
  }

  async commitVersion(next: DocumentRecord, expectedVersion: number): Promise<boolean> {
    const current = this.documents.get(next.id)
    if (!current || current.tenantId !== next.tenantId || current.version !== expectedVersion) {
      return false
    }
    this.documents.set(next.id, { ...next })
    const list = this.versions.get(next.id) ?? []
    list.push({
      documentId: next.id,
      version: next.version,
      blobKey: next.blobKey,
      sizeBytes: next.sizeBytes,
      createdAt: next.updatedAt,
      createdBy: next.ownerId,
    })
    this.versions.set(next.id, list)
    return true
  }

  async rename(tenantId: string, id: string, name: string): Promise<DocumentRecord | null> {
    const current = await this.get(tenantId, id)
    if (!current) return null
    const next = { ...current, name, updatedAt: Date.now() }
    this.documents.set(id, next)
    return next
  }

  async remove(tenantId: string, id: string): Promise<boolean> {
    const current = await this.get(tenantId, id)
    if (!current) return false
    this.documents.delete(id)
    this.versions.delete(id)
    return true
  }

  async listVersions(tenantId: string, id: string): Promise<DocumentVersionMeta[]> {
    if (!(await this.get(tenantId, id))) return []
    return (this.versions.get(id) ?? [])
      .map(({ documentId, version, sizeBytes, createdAt, createdBy }) => ({
        documentId,
        version,
        sizeBytes,
        createdAt,
        createdBy,
      }))
      .sort((a, b) => b.version - a.version)
  }

  async getVersion(tenantId: string, id: string, version: number): Promise<VersionRecord | null> {
    if (!(await this.get(tenantId, id))) return null
    return (this.versions.get(id) ?? []).find((entry) => entry.version === version) ?? null
  }
}
