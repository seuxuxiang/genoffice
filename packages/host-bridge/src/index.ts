import type {
  DocumentListPage,
  DocumentMeta,
  DocumentVersionMeta,
  HostAppId,
  HostSession,
} from '@genoffice/host-contract'
import { documentEtag, documentVirtualPath, mimeForDocumentName, parseEtagVersion } from '@genoffice/host-contract'

export const CSRF_COOKIE = 'genoffice_csrf'
export const CSRF_HEADER = 'x-genoffice-csrf'

export class HostRpcError extends Error {
  constructor(
    readonly status: number,
    readonly code: string,
    message: string,
  ) {
    super(message)
    this.name = 'HostRpcError'
  }
}

/** Another tab saved first; `current` is the newer server copy. */
export class DocumentConflictError extends HostRpcError {
  constructor(
    message: string,
    readonly current?: DocumentMeta,
  ) {
    super(409, 'conflict', message)
    this.name = 'DocumentConflictError'
  }
}

export interface TransportOptions {
  baseUrl?: string
  fetchImpl?: typeof fetch
  csrfToken?: () => string | null
}

export function readCookie(name: string): string | null {
  if (typeof document === 'undefined') return null
  for (const part of document.cookie.split(';')) {
    const [key, ...rest] = part.trim().split('=')
    if (key === name) return decodeURIComponent(rest.join('='))
  }
  return null
}

export class Transport {
  private readonly baseUrl: string
  private readonly fetchImpl: typeof fetch
  private readonly csrfToken: () => string | null

  constructor(options: TransportOptions = {}) {
    this.baseUrl = (options.baseUrl ?? '').replace(/\/$/, '')
    this.fetchImpl = options.fetchImpl ?? ((input, init) => fetch(input, init))
    this.csrfToken = options.csrfToken ?? (() => readCookie(CSRF_COOKIE))
  }

  url(path: string): string {
    return `${this.baseUrl}${path}`
  }

  async send(path: string, options: RequestInit = {}): Promise<Response> {
    const method = (options.method ?? 'GET').toUpperCase()
    const headers = new Headers(options.headers)
    if (method !== 'GET' && method !== 'HEAD') {
      const token = this.csrfToken()
      if (token) headers.set(CSRF_HEADER, token)
    }
    let response: Response
    try {
      response = await this.fetchImpl(this.url(path), {
        ...options,
        method,
        headers,
        credentials: 'same-origin',
      })
    } catch (error) {
      throw new HostRpcError(0, 'internal', `无法连接服务器：${error instanceof Error ? error.message : String(error)}`)
    }
    if (!response.ok) throw await toError(response)
    return response
  }

  async json<T>(path: string, options: RequestInit = {}): Promise<T> {
    const headers = new Headers(options.headers)
    headers.set('accept', 'application/json')
    return (await (await this.send(path, { ...options, headers })).json()) as T
  }
}

async function toError(response: Response): Promise<HostRpcError> {
  let code = 'internal'
  let message = `${response.status} ${response.statusText}`
  try {
    const payload = (await response.json()) as { error?: { code?: string; message?: string } }
    if (payload.error?.code) code = payload.error.code
    if (payload.error?.message) message = payload.error.message
  } catch {
    /* plain-text body keeps the status line */
  }
  if (response.status === 401) code = 'unauthorized'
  if (response.status === 403 && code === 'internal') code = 'forbidden'
  if (response.status === 404) code = 'not-found'
  if (response.status === 409 && code === 'internal') code = 'conflict'
  if (response.status === 412) code = 'precondition-failed'
  if (response.status === 413) code = 'payload-too-large'
  return new HostRpcError(response.status, code, message)
}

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

export class DocumentClient {
  readonly transport: Transport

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

  async read(id: string): Promise<{ meta: DocumentMeta; bytes: Uint8Array; etag: string }> {
    const response = await this.transport.send(`/api/documents/${encodeURIComponent(id)}/content`)
    const meta = await this.metaFromHeaders(response, id)
    return { meta, bytes: new Uint8Array(await response.arrayBuffer()), etag: response.headers.get('etag') ?? documentEtag(meta.version) }
  }

  async readText(id: string): Promise<string> {
    return new TextDecoder().decode((await this.read(id)).bytes)
  }

  async create(input: CreateDocumentInput): Promise<DocumentMeta> {
    const params = new URLSearchParams({ name: input.name, app: String(input.appId) })
    return this.transport.json<DocumentMeta>(`/api/documents?${params.toString()}`, {
      method: 'POST',
      body: input.data,
      headers: { 'content-type': input.mime ?? mimeForDocumentName(input.name) },
    })
  }

  async update(id: string, data: BodyInit, version: number, mime?: string): Promise<DocumentMeta> {
    try {
      return await this.transport.json<DocumentMeta>(`/api/documents/${encodeURIComponent(id)}/content`, {
        method: 'PUT',
        body: data,
        headers: { 'content-type': mime ?? 'application/octet-stream', 'if-match': documentEtag(version) },
      })
    } catch (error) {
      if (error instanceof HostRpcError && (error.status === 409 || error.status === 412)) {
        throw new DocumentConflictError(error.message, await this.get(id).catch(() => undefined))
      }
      throw error
    }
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
    return this.transport.json<DocumentVersionMeta[]>(`/api/documents/${encodeURIComponent(id)}/versions`)
  }

  async readVersion(id: string, version: number): Promise<Uint8Array> {
    const response = await this.transport.send(`/api/documents/${encodeURIComponent(id)}/versions/${version}/content`)
    return new Uint8Array(await response.arrayBuffer())
  }

  contentUrl(id: string): string {
    return this.transport.url(`/api/documents/${encodeURIComponent(id)}/content`)
  }

  private async metaFromHeaders(response: Response, id: string): Promise<DocumentMeta> {
    const version = parseEtagVersion(response.headers.get('etag')) ?? 1
    const name = decodeURIComponent(response.headers.get('x-genoffice-name') ?? id)
    return {
      id,
      appId: (response.headers.get('x-genoffice-app') ?? 'docs') as DocumentMeta['appId'],
      name,
      mime: response.headers.get('content-type') ?? 'application/octet-stream',
      sizeBytes: Number(response.headers.get('content-length') ?? 0),
      version,
      tenantId: response.headers.get('x-genoffice-tenant') ?? '',
      ownerId: response.headers.get('x-genoffice-owner') ?? '',
      createdAt: 0,
      updatedAt: 0,
    }
  }
}

export function createDocumentClient(options: TransportOptions = {}): DocumentClient {
  return new DocumentClient(options)
}

export class SessionClient {
  private readonly transport: Transport

  constructor(options: TransportOptions = {}) {
    this.transport = new Transport(options)
  }

  async me(): Promise<HostSession | null> {
    try {
      return await this.transport.json<HostSession>('/api/me')
    } catch (error) {
      if (error instanceof HostRpcError && error.status === 401) return null
      throw error
    }
  }

  async login(input: { tenantId?: string; userId?: string; displayName?: string } = {}): Promise<HostSession> {
    return this.transport.json<HostSession>('/api/auth/login', {
      method: 'POST',
      body: JSON.stringify(input),
      headers: { 'content-type': 'application/json' },
    })
  }

  async logout(): Promise<void> {
    await this.transport.send('/api/auth/logout', { method: 'POST' })
  }
}

export function createSessionClient(options: TransportOptions = {}): SessionClient {
  return new SessionClient(options)
}

export async function requireSession(options: TransportOptions = {}): Promise<HostSession> {
  const client = new SessionClient(options)
  const session = await client.me()
  if (session) return session
  const loggedIn = await client.login()
  if (loggedIn) return loggedIn
  throw new HostRpcError(401, 'unauthorized', '会话已过期，请重新登录')
}

/** The document a tab has open, plus the version it may overwrite. */
export class WebDocumentSession {
  private meta: DocumentMeta
  private bytes: Uint8Array | null

  constructor(
    private readonly client: DocumentClient,
    meta: DocumentMeta,
    bytes: Uint8Array | null = null,
  ) {
    this.meta = meta
    this.bytes = bytes
  }

  get id(): string {
    return this.meta.id
  }
  get name(): string {
    return this.meta.name
  }
  get version(): number {
    return this.meta.version
  }
  get info(): DocumentMeta {
    return this.meta
  }
  get path(): string {
    return documentVirtualPath(this.meta.id, this.meta.name)
  }

  async read(): Promise<Uint8Array> {
    this.bytes ??= (await this.client.read(this.meta.id)).bytes
    return this.bytes
  }

  async save(data: BodyInit, mime?: string): Promise<DocumentMeta> {
    this.meta = await this.client.update(this.meta.id, data, this.meta.version, mime)
    if (data instanceof Blob) this.bytes = new Uint8Array(await data.arrayBuffer())
    else if (data instanceof ArrayBuffer) this.bytes = new Uint8Array(data)
    else if (ArrayBuffer.isView(data)) {
      const view = data as ArrayBufferView
      this.bytes = new Uint8Array(view.buffer.slice(view.byteOffset, view.byteOffset + view.byteLength))
    } else if (typeof data === 'string') this.bytes = new TextEncoder().encode(data)
    return this.meta
  }

  async rename(name: string): Promise<DocumentMeta> {
    this.meta = await this.client.rename(this.meta.id, name)
    return this.meta
  }

  adopt(meta: DocumentMeta): string {
    this.meta = meta
    this.bytes = null
    return this.path
  }
}

export async function bootDocument(
  client: DocumentClient,
  appId: HostAppId,
  query: URLSearchParams = new URLSearchParams(globalThis.location?.search ?? ''),
): Promise<WebDocumentSession | null> {
  const id = query.get('doc')
  if (id) {
    const [meta, content] = await Promise.all([client.get(id), client.read(id)])
    return new WebDocumentSession(client, meta, content.bytes)
  }
  const page = await client.list({ app: appId, limit: 1 })
  const newest = page.items[0]
  if (!newest) return null
  return new WebDocumentSession(client, newest, (await client.read(newest.id)).bytes)
}

export async function createDocument(
  client: DocumentClient,
  input: { name: string; appId: HostAppId; data: BodyInit; mime?: string },
): Promise<WebDocumentSession> {
  return new WebDocumentSession(client, await client.create(input))
}

/**
 * Wrap the working overrides in a Proxy: anything the desktop bridge had that
 * has no meaning in a browser (`getPrinters`, `print`, Zotero, ...) resolves to
 * a per-name safe default instead of throwing.
 */
export function createWebHost<T extends object>(
  overrides: Record<string, unknown>,
  options: { values?: Record<string, unknown>; flag?: boolean } = {},
): T {
  const target = overrides
  const values = options.values ?? {}
  const cache = new Map<string, unknown>()

  const fallback = (prop: string): unknown => {
    if (/^on[A-Z]/.test(prop)) return () => () => {}
    if (/^(get|list|read)[A-Z]/.test(prop)) return async () => null
    if (/^(is|has|can)[A-Z]/.test(prop)) return () => options.flag ?? false
    return async () => undefined
  }

  return new Proxy(target, {
    get(t, prop, receiver) {
      if (typeof prop !== 'string') return Reflect.get(t, prop, receiver)
      if (prop === 'then') return undefined
      if (Object.prototype.hasOwnProperty.call(t, prop)) return Reflect.get(t, prop, receiver)
      if (Object.prototype.hasOwnProperty.call(values, prop)) {
        const value = values[prop]
        return typeof value === 'function' ? value : async () => value
      }
      if (!cache.has(prop)) cache.set(prop, fallback(prop))
      return cache.get(prop)
    },
    has() {
      return true
    },
  }) as T
}

export function installWebHost<T extends object>(name: string, host: T): T {
  ;(globalThis as unknown as Record<string, unknown>)[name] = host
  return host
}

/**
 * `crypto.randomUUID` needs a secure context; a LAN deployment over plain HTTP is
 * not one. Derive a v4 UUID from `getRandomValues` when it is missing.
 */
export function installRandomUuid(): void {
  const crypto = globalThis.crypto as (Crypto & { randomUUID?: () => string }) | undefined
  if (!crypto || typeof crypto.randomUUID === 'function' || !crypto.getRandomValues) return
  crypto.randomUUID = (() => {
    const bytes = new Uint8Array(16)
    crypto.getRandomValues(bytes)
    bytes[6] = (bytes[6]! & 0x0f) | 0x40
    bytes[8] = (bytes[8]! & 0x3f) | 0x80
    const hex = Array.from(bytes, (byte) => byte.toString(16).padStart(2, '0')).join('')
    return `${hex.slice(0, 8)}-${hex.slice(8, 12)}-${hex.slice(12, 16)}-${hex.slice(16, 20)}-${hex.slice(20)}`
  }) as Crypto['randomUUID']
}

export function pickFile(accept: string, multiple = false): Promise<File[]> {
  return new Promise((resolve) => {
    const input = document.createElement('input')
    input.type = 'file'
    input.accept = accept
    input.multiple = multiple
    input.style.display = 'none'
    let settled = false
    const finish = (files: File[]): void => {
      if (settled) return
      settled = true
      input.remove()
      resolve(files)
    }
    input.addEventListener('change', () => finish(Array.from(input.files ?? [])))
    input.addEventListener('cancel', () => finish([]))
    document.body.appendChild(input)
    input.click()
  })
}

export function bytesUrl(bytes: Uint8Array | ArrayBuffer, mime: string): string {
  const blob = bytes instanceof Uint8Array ? new Blob([bytes as BlobPart], { type: mime }) : new Blob([bytes], { type: mime })
  return URL.createObjectURL(blob)
}

export function textBytesUrl(text: string, mime = 'text/plain; charset=utf-8'): string {
  return URL.createObjectURL(new Blob([text], { type: mime }))
}

export async function readFileBytes(file: File): Promise<Uint8Array> {
  return new Uint8Array(await file.arrayBuffer())
}

export function downloadBytes(name: string, bytes: Uint8Array | ArrayBuffer, mime = 'application/octet-stream'): void {
  const url = bytesUrl(bytes, mime)
  const anchor = document.createElement('a')
  anchor.href = url
  anchor.download = name
  document.body.appendChild(anchor)
  anchor.click()
  anchor.remove()
  setTimeout(() => URL.revokeObjectURL(url), 10_000)
}

export function downloadText(name: string, text: string, mime = 'text/plain; charset=utf-8'): void {
  downloadBytes(name, new TextEncoder().encode(text), mime)
}

/** Replace the page with a readable failure instead of a blank editor. */
export function showBootError(error: unknown): void {
  const message = error instanceof Error ? error.message : String(error)
  console.error('[genoffice] boot failed:', error)
  const render = (): void => {
    let host = document.getElementById('genoffice-boot-error')
    if (host) return
    host = document.createElement('div')
    host.id = 'genoffice-boot-error'
    host.setAttribute('role', 'alert')
    host.style.cssText =
      'position:fixed;inset:0;z-index:2147483647;display:flex;flex-direction:column;align-items:center;justify-content:center;gap:12px;padding:32px;font:14px/1.6 system-ui,sans-serif;background:Canvas;color:CanvasText;text-align:center'
    const title = document.createElement('h1')
    title.textContent = '无法打开文档'
    title.style.cssText = 'font-size:20px;margin:0'
    const body = document.createElement('p')
    body.textContent = message
    const link = document.createElement('a')
    link.href = '/'
    link.textContent = '返回文件列表'
    host.append(title, body, link)
    document.body.appendChild(host)
  }
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', render, { once: true })
  else render()
}
