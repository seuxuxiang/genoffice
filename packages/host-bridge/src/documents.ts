import type {
  DocumentListPage,
  DocumentMeta,
  DocumentVersionMeta,
  HostAppId,
} from '@genoffice/host-contract'
import { documentEtag, mimeForDocumentName, parseEtagVersion } from '@genoffice/host-contract'
import { DocumentConflictError, HostRpcError } from './errors'
import { Transport, type TransportOptions } from './http'

export interface ListDocumentsQuery {
  app?: HostAppId | string
  q?: string
  cursor?: string
  limit?: number
}

export interface CreateDocumentInput {
  name: string
  appId: HostAppId | string
  data: BodyInit
  mime?: string
}

export interface ReadDocumentResult {
  meta: DocumentMeta
  bytes: Uint8Array
  etag: string
}

/**
 * Asks for `/api/documents/...` and hides the HTTP shapes from the editors.
 * Every mutating call carries the CSRF token; saves carry `If-Match` so a
 * second tab cannot silently overwrite a newer version.
 */
export class DocumentClient {
  private readonly transport: Transport

  constructor(options: TransportOptions = {}) {
    this.transport = new Transport(options)
  }

  async list(query: ListDocumentsQuery = {}): Promise<DocumentListPage> {
    const params = new URLSearchParams()
    if (query.app) params.set('app', query.app)
    if (query.q) params.set('q', query.q)
    if (query.cursor) params.set('cursor', query.cursor)
    if (query.limit) params.set('limit', String(query.limit))
    const suffix = params.toString() === '' ? '' : `?${params.toString()}`
    return this.transport.json<DocumentListPage>(`/api/documents${suffix}`)
  }

  async get(id: string): Promise<DocumentMeta> {
    return this.transport.json<DocumentMeta>(`/api/documents/${encodeURIComponent(id)}`)
  }

  async read(id: string): Promise<ReadDocumentResult> {
    const response = await this.transport.send(
      `/api/documents/${encodeURIComponent(id)}/content`,
      { headers: { accept: '*/*' } },
    )
    const meta = metaFromHeaders(response.headers, id)
    const bytes = new Uint8Array(await response.arrayBuffer())
    return { meta, bytes, etag: response.headers.get('etag') ?? documentEtag(meta.version) }
  }

  async readText(id: string): Promise<string> {
    const { bytes } = await this.read(id)
    return new TextDecoder().decode(bytes)
  }

  async create(input: CreateDocumentInput): Promise<DocumentMeta> {
    const params = new URLSearchParams({ name: input.name, app: String(input.appId) })
    return this.transport.json<DocumentMeta>(`/api/documents?${params.toString()}`, {
      method: 'POST',
      body: input.data,
      headers: {
        'content-type': input.mime ?? mimeForDocumentName(input.name),
      },
    })
  }

  async update(id: string, data: BodyInit, version: number, mime?: string): Promise<DocumentMeta> {
    try {
      return await this.transport.json<DocumentMeta>(
        `/api/documents/${encodeURIComponent(id)}/content`,
        {
          method: 'PUT',
          body: data,
          headers: {
            'content-type': mime ?? 'application/octet-stream',
            'if-match': documentEtag(version),
          },
        },
      )
    } catch (error) {
      if (error instanceof HostRpcError && (error.status === 409 || error.status === 412)) {
        const current = await this.get(id).catch(() => undefined)
        throw new DocumentConflictError(error.message, current)
      }
      throw error
    }
  }

  async updateText(id: string, text: string, version: number, mime?: string): Promise<DocumentMeta> {
    return this.update(id, new TextEncoder().encode(text), version, mime)
  }

  async rename(id: string, name: string): Promise<DocumentMeta> {
    return this.transport.json<DocumentMeta>(`/api/documents/${encodeURIComponent(id)}`, {
      method: 'PATCH',
      body: JSON.stringify({ name }),
      headers: { 'content-type': 'application/json' },
    })
  }

  async remove(id: string): Promise<void> {
    await this.transport.send(`/api/documents/${encodeURIComponent(id)}`, { method: 'DELETE' })
  }

  async versions(id: string): Promise<DocumentVersionMeta[]> {
    return this.transport.json<DocumentVersionMeta[]>(
      `/api/documents/${encodeURIComponent(id)}/versions`,
    )
  }

  async readVersion(id: string, version: number): Promise<Uint8Array> {
    const response = await this.transport.send(
      `/api/documents/${encodeURIComponent(id)}/versions/${version}/content`,
      { headers: { accept: '*/*' } },
    )
    return new Uint8Array(await response.arrayBuffer())
  }

  /** Same-origin URL that streams the current bytes (an <img>/<iframe> source). */
  contentUrl(id: string): string {
    return this.transport.url(`/api/documents/${encodeURIComponent(id)}/content`)
  }
}

export function createDocumentClient(options: TransportOptions = {}): DocumentClient {
  return new DocumentClient(options)
}

function metaFromHeaders(headers: Headers, id: string): DocumentMeta {
  const version = parseEtagVersion(headers.get('etag')) ?? 1
  return {
    id,
    appId: (headers.get('x-genoffice-app') ?? 'docs') as DocumentMeta['appId'],
    name: decodeURIComponent(headers.get('x-genoffice-name') ?? id),
    mime: headers.get('content-type') ?? 'application/octet-stream',
    sizeBytes: Number(headers.get('content-length') ?? 0),
    version,
    tenantId: headers.get('x-genoffice-tenant') ?? '',
    ownerId: headers.get('x-genoffice-owner') ?? '',
    createdAt: 0,
    updatedAt: 0,
  }
}
