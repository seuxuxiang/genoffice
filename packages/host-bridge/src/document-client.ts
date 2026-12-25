import type { DocumentListPage, DocumentMeta } from '@genoffice/host-contract'
import { CSRF_HEADER, resolveCsrf, type CsrfProvider } from './csrf.js'
import { HostRpcError } from './transport.js'

export class DocumentConflictError extends Error {
  readonly code = 'version_conflict'
  constructor(readonly currentVersion: number) {
    super('document was modified by another writer')
    this.name = 'DocumentConflictError'
  }
}

export type DocumentBody = Uint8Array | ArrayBuffer | string

export interface DocumentClientOptions {
  baseUrl?: string
  fetch?: typeof fetch
  headers?: () => Record<string, string>
  /** CSRF token for cookie-authenticated writes; defaults to the csrf cookie */
  csrf?: CsrfProvider
}

interface ApiErrorBody {
  error?: { code?: string; message?: string; currentVersion?: number }
}

export interface DocumentClient {
  list(options?: { limit?: number; cursor?: string }): Promise<DocumentListPage>
  get(id: string): Promise<DocumentMeta>
  /** metadata + bytes in one call, for the editor's open path */
  open(id: string, version?: number): Promise<{ meta: DocumentMeta; bytes: ArrayBuffer }>
  create(input: { name: string; mime: string; bytes: DocumentBody }): Promise<DocumentMeta>
  update(input: {
    id: string
    bytes: DocumentBody
    /** version the caller last read; becomes If-Match */
    ifMatch: number
    mime?: string
  }): Promise<DocumentMeta>
  remove(id: string): Promise<void>
}

/**
 * The document half of the host bridge. Unlike the RPC channels this is a real
 * resource API: ids, immutable versions and `If-Match` concurrency checks.
 */
export function createDocumentClient(options: DocumentClientOptions = {}): DocumentClient {
  const baseUrl = (options.baseUrl ?? '').replace(/\/+$/, '')
  const request = options.fetch ?? globalThis.fetch

  function headers(extra: Record<string, string> = {}): Record<string, string> {
    return { ...options.headers?.(), ...extra }
  }

  function mutationHeaders(extra: Record<string, string> = {}): Record<string, string> {
    const csrf = resolveCsrf(options.csrf)
    return headers({ ...(csrf ? { [CSRF_HEADER]: csrf } : {}), ...extra })
  }

  async function errorFrom(response: Response): Promise<never> {
    let body: ApiErrorBody | null = null
    try {
      body = (await response.json()) as ApiErrorBody
    } catch {
      body = null
    }
    if (response.status === 409 && body?.error?.currentVersion) {
      throw new DocumentConflictError(body.error.currentVersion)
    }
    throw new HostRpcError(
      body?.error?.code ?? `http_${response.status}`,
      body?.error?.message ?? `HTTP ${response.status}`,
      response.status,
    )
  }

  async function expectJson<T>(response: Response): Promise<T> {
    if (!response.ok) await errorFrom(response)
    return (await response.json()) as T
  }

  async function getMeta(id: string): Promise<DocumentMeta> {
    const response = await request(`${baseUrl}/api/documents/${encodeURIComponent(id)}`, {
      headers: headers(),
      credentials: 'include',
    })
    const body = await expectJson<{ document: DocumentMeta }>(response)
    return body.document
  }

  return {
    async list(input = {}) {
      const params = new URLSearchParams()
      if (input.limit) params.set('limit', String(input.limit))
      if (input.cursor) params.set('cursor', input.cursor)
      const query = params.toString() ? `?${params}` : ''
      const response = await request(`${baseUrl}/api/documents${query}`, {
        headers: headers(),
        credentials: 'include',
      })
      return expectJson<DocumentListPage>(response)
    },

    get: getMeta,

    async open(id, version) {
      const query = version ? `?version=${version}` : ''
      const [meta, content] = await Promise.all([
        getMeta(id),
        request(`${baseUrl}/api/documents/${encodeURIComponent(id)}/content${query}`, {
          headers: headers(),
          credentials: 'include',
        }),
      ])
      if (!content.ok) await errorFrom(content)
      return { meta, bytes: await content.arrayBuffer() }
    },

    async create(input) {
      const params = new URLSearchParams({ name: input.name, mime: input.mime })
      const response = await request(`${baseUrl}/api/documents?${params}`, {
        method: 'POST',
        headers: mutationHeaders({ 'content-type': input.mime }),
        credentials: 'include',
        body: input.bytes as unknown as RequestInit['body'],
      })
      const body = await expectJson<{ document: DocumentMeta }>(response)
      return body.document
    },

    async update(input) {
      const query = input.mime ? `?mime=${encodeURIComponent(input.mime)}` : ''
      const response = await request(
        `${baseUrl}/api/documents/${encodeURIComponent(input.id)}/content${query}`,
        {
          method: 'PUT',
          headers: mutationHeaders({
            'if-match': `"v${input.ifMatch}"`,
            ...(input.mime ? { 'content-type': input.mime } : {}),
          }),
          credentials: 'include',
          body: input.bytes as unknown as RequestInit['body'],
        },
      )
      const body = await expectJson<{ document: DocumentMeta }>(response)
      return body.document
    },

    async remove(id) {
      const response = await request(`${baseUrl}/api/documents/${encodeURIComponent(id)}`, {
        method: 'DELETE',
        headers: mutationHeaders(),
        credentials: 'include',
      })
      if (!response.ok) await errorFrom(response)
    },
  }
}
