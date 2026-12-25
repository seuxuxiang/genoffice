import { randomUUID } from 'node:crypto'
import { readFile } from 'node:fs/promises'
import type {
  DocumentListPage,
  DocumentMeta,
  DocumentVersionMeta,
  HostSession,
} from '@genoffice/host-contract'
import {
  appForDocumentName,
  extensionOf,
  HOST_APPS,
  hostApp,
  isValidDocumentName,
  mimeForDocumentName,
  sanitizeDocumentName,
} from '@genoffice/host-contract'
import type { BlobStore } from './blob-store'
import type { ApiConfig } from './config'
import { badRequest, conflict, notFound, tooLarge } from './errors'
import type { DocumentRecord, Repository } from './repository'

export interface CreateDocumentRequest {
  name: string
  appId?: string
  bytes: Uint8Array
  mime?: string
}

/**
 * All document rules in one place: validation, blob/row pairing, optimistic
 * versioning. The HTTP layer only translates.
 */
export class DocumentService {
  constructor(
    private readonly repo: Repository,
    private readonly blobs: BlobStore,
    private readonly config: ApiConfig,
  ) {}

  private blobKey(tenantId: string, id: string, version: number): string {
    return `${tenantId}/${id}/v${version}-${randomUUID().slice(0, 8)}`
  }

  private assertSize(bytes: Uint8Array): void {
    if (bytes.byteLength > this.config.maxDocumentBytes) {
      throw tooLarge(
        `文档超过上限 ${Math.floor(this.config.maxDocumentBytes / (1024 * 1024))} MB`,
      )
    }
  }

  async list(
    session: HostSession,
    query: { app?: string; q?: string; cursor?: string; limit?: number },
  ): Promise<DocumentListPage> {
    const limit = Math.min(Math.max(query.limit ?? 50, 1), 200)
    const page = await this.repo.list(session.tenantId, {
      app: query.app,
      q: query.q,
      cursor: query.cursor,
      limit,
    })
    return {
      items: page.items.map(stripBlobKey),
      ...(page.nextCursor ? { nextCursor: page.nextCursor } : {}),
    }
  }

  async get(session: HostSession, id: string): Promise<DocumentMeta> {
    return stripBlobKey(await this.require(session, id))
  }

  private async require(session: HostSession, id: string): Promise<DocumentRecord> {
    const record = await this.repo.get(session.tenantId, id)
    if (!record) throw notFound()
    return record
  }

  async create(session: HostSession, request: CreateDocumentRequest): Promise<DocumentMeta> {
    this.assertSize(request.bytes)
    const name = sanitizeDocumentName(request.name)
    if (extensionOf(name) === '') throw badRequest('文件名缺少扩展名')
    const app = request.appId ? hostApp(request.appId) : appForDocumentName(name)
    if (!app) throw badRequest(`不支持的文档类型：${extensionOf(name) || name}`)
    if (!app.extensions.includes(extensionOf(name))) {
      throw badRequest(`${app.name} 不接受 .${extensionOf(name)} 文件`)
    }
    if (!isValidDocumentName(name)) throw badRequest('文件名不合法')

    const id = `doc_${randomUUID().replaceAll('-', '').slice(0, 20)}`
    const now = Date.now()
    const record: DocumentRecord = {
      id,
      tenantId: session.tenantId,
      ownerId: session.userId,
      appId: app.id,
      name,
      mime:
        request.mime && request.mime !== 'application/octet-stream'
          ? request.mime
          : mimeForDocumentName(name),
      sizeBytes: request.bytes.byteLength,
      version: 1,
      blobKey: this.blobKey(session.tenantId, id, 1),
      createdAt: now,
      updatedAt: now,
    }
    await this.blobs.put(record.blobKey, request.bytes)
    try {
      await this.repo.create(record)
    } catch (error) {
      await this.blobs.delete(record.blobKey)
      throw error
    }
    return stripBlobKey(record)
  }

  async readContent(
    session: HostSession,
    id: string,
  ): Promise<{ meta: DocumentMeta; bytes: Uint8Array }> {
    const record = await this.require(session, id)
    const bytes = await this.blobs.get(record.blobKey)
    if (!bytes) throw notFound('文档内容已丢失')
    return { meta: stripBlobKey(record), bytes }
  }

  async save(
    session: HostSession,
    id: string,
    expectedVersion: number,
    bytes: Uint8Array,
    mime?: string,
  ): Promise<DocumentMeta> {
    this.assertSize(bytes)
    const current = await this.require(session, id)
    if (current.version !== expectedVersion) {
      throw conflict(`文档当前是第 ${current.version} 版，你的修改基于第 ${expectedVersion} 版`)
    }
    const next: DocumentRecord = {
      ...current,
      version: current.version + 1,
      sizeBytes: bytes.byteLength,
      mime: mime ?? current.mime,
      blobKey: this.blobKey(session.tenantId, id, current.version + 1),
      updatedAt: Date.now(),
      ownerId: session.userId,
    }
    await this.blobs.put(next.blobKey, bytes)
    const committed = await this.repo.commitVersion(next, expectedVersion)
    if (!committed) {
      await this.blobs.delete(next.blobKey)
      throw conflict()
    }
    return stripBlobKey(next)
  }

  async rename(session: HostSession, id: string, name: string): Promise<DocumentMeta> {
    const clean = sanitizeDocumentName(name)
    if (!isValidDocumentName(clean)) throw badRequest('文件名不合法')
    const app = appForDocumentName(clean)
    if (!app) throw badRequest(`不支持的文档类型：${extensionOf(clean) || clean}`)
    const renamed = await this.repo.rename(session.tenantId, id, clean)
    if (!renamed) throw notFound()
    return stripBlobKey(renamed)
  }

  async remove(session: HostSession, id: string): Promise<void> {
    const record = await this.require(session, id)
    const versions = await this.repo.listVersions(session.tenantId, id)
    const removed = await this.repo.remove(session.tenantId, id)
    if (!removed) throw notFound()
    await Promise.all(
      versions.map(async (version) => {
        const stored = await this.repo.getVersion(session.tenantId, id, version.version)
        if (stored) await this.blobs.delete(stored.blobKey)
      }),
    )
    await this.blobs.delete(record.blobKey)
  }

  async versions(session: HostSession, id: string): Promise<DocumentVersionMeta[]> {
    await this.require(session, id)
    return this.repo.listVersions(session.tenantId, id)
  }

  async readVersionContent(
    session: HostSession,
    id: string,
    version: number,
  ): Promise<{ bytes: Uint8Array; meta: DocumentMeta }> {
    const record = await this.require(session, id)
    const stored = await this.repo.getVersion(session.tenantId, id, version)
    if (!stored) throw notFound('版本不存在')
    const bytes = await this.blobs.get(stored.blobKey)
    if (!bytes) throw notFound('版本内容已丢失')
    return { bytes, meta: stripBlobKey(record) }
  }

  /**
   * Put a starter .docx in the tenant so a fresh B/S install has something to
   * open. A no-op when any document already exists.
   */
  async seedDocx(session: HostSession, path: string): Promise<DocumentMeta | null> {
    const existing = await this.repo.list(session.tenantId, { limit: 1 })
    if (existing.items.length > 0) return null
    const bytes = new Uint8Array(await readFile(path))
    const name = '欢迎使用 GenOffice.docx'
    return this.create(session, { name, appId: 'docs', bytes })
  }

  /** Every editor the server will host, as the portal lists them. */
  apps(): typeof HOST_APPS {
    return HOST_APPS
  }
}

function stripBlobKey(record: DocumentRecord): DocumentMeta {
  const { blobKey: _blobKey, ...meta } = record
  return meta
}
