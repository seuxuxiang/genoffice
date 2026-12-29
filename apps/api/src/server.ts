import { createHmac, randomBytes, randomUUID, timingSafeEqual } from 'node:crypto'
import { createReadStream, existsSync } from 'node:fs'
import { mkdir, readFile, rm, stat, writeFile } from 'node:fs/promises'
import { createServer, type IncomingMessage, type Server, type ServerResponse } from 'node:http'
import { dirname, extname, join, normalize, resolve } from 'node:path'
import {
  appForDocumentName,
  documentEtag,
  extensionOf,
  HOST_APPS,
  hostApp,
  isValidDocumentName,
  mimeForDocumentName,
  parseEtagVersion,
  sanitizeDocumentName,
  type DocumentListPage,
  type DocumentMeta,
  type DocumentVersionMeta,
  type HostSession,
} from '@genoffice/host-contract'

// ---------------------------------------------------------------- config

export interface ApiConfig {
  host: string
  port: number
  webRoot: string
  dataDir: string
  dbDriver: 'memory' | 'sqlite'
  sqlitePath: string
  blobDriver: 'memory' | 'local'
  blobDir: string
  authMode: 'dev' | 'proxy'
  sessionSecret: string
  sessionTtlMs: number
  devTenant: string
  devUser: string
  devDisplayName: string
  maxDocumentBytes: number
  seedDocx: string | null
  proxyHeaders: { tenant: string; user: string; name: string }
}

export function loadConfig(env: NodeJS.ProcessEnv = process.env, cwd = process.cwd()): ApiConfig {
  const dataDir = resolve(cwd, env.GENOFFICE_DATA_DIR ?? '.genoffice-data')
  return {
    host: env.HOST ?? '0.0.0.0',
    port: Number(env.PORT ?? 8787),
    webRoot: resolve(cwd, env.GENOFFICE_WEB_ROOT ?? 'out/web'),
    dataDir,
    dbDriver: (env.DB_DRIVER as ApiConfig['dbDriver']) ?? 'sqlite',
    sqlitePath: resolve(cwd, env.SQLITE_PATH ?? `${dataDir}/genoffice.sqlite`),
    blobDriver: (env.BLOB_DRIVER as ApiConfig['blobDriver']) ?? 'local',
    blobDir: resolve(cwd, env.BLOB_DIR ?? `${dataDir}/blobs`),
    authMode: (env.AUTH_MODE as ApiConfig['authMode']) ?? 'dev',
    sessionSecret: env.SESSION_SECRET ?? 'genoffice-dev-session-secret',
    sessionTtlMs: Number(env.SESSION_TTL_MS ?? 7 * 24 * 60 * 60 * 1000),
    devTenant: env.GENOFFICE_TENANT ?? 'default',
    devUser: env.GENOFFICE_USER ?? 'local-user',
    devDisplayName: env.GENOFFICE_DISPLAY_NAME ?? '本地用户',
    maxDocumentBytes: Number(env.MAX_DOCUMENT_BYTES ?? 256 * 1024 * 1024),
    seedDocx: env.GENOFFICE_SEED_DOCX ? resolve(cwd, env.GENOFFICE_SEED_DOCX) : null,
    proxyHeaders: {
      tenant: env.GENOFFICE_PROXY_TENANT_HEADER ?? 'x-auth-request-tenant',
      user: env.GENOFFICE_PROXY_USER_HEADER ?? 'x-auth-request-user',
      name: env.GENOFFICE_PROXY_NAME_HEADER ?? 'x-auth-request-name',
    },
  }
}

// ---------------------------------------------------------------- errors

export class ApiError extends Error {
  constructor(
    readonly status: number,
    readonly code: string,
    message: string,
  ) {
    super(message)
    this.name = 'ApiError'
  }
}

const badRequest = (message: string): ApiError => new ApiError(400, 'bad-request', message)
const notFound = (message = '文档不存在'): ApiError => new ApiError(404, 'not-found', message)
const conflict = (message = '文档已被其他窗口修改'): ApiError => new ApiError(409, 'conflict', message)
const unauthorized = (message = '未登录'): ApiError => new ApiError(401, 'unauthorized', message)
const csrfRejected = (): ApiError => new ApiError(403, 'csrf', 'CSRF 校验失败，请刷新页面后重试')
const tooLarge = (message: string): ApiError => new ApiError(413, 'payload-too-large', message)

// ---------------------------------------------------------------- repository

interface DocumentRecord extends DocumentMeta {
  blobKey: string
}

interface VersionRecord {
  version: number
  blobKey: string
  sizeBytes: number
  createdAt: number
  createdBy: string
}

interface ListQuery {
  app?: string
  q?: string
  cursor?: string
  limit: number
}

interface Repository {
  init(): Promise<void>
  close(): Promise<void>
  list(tenantId: string, query: ListQuery): Promise<DocumentListPage & { records: DocumentRecord[] }>
  get(tenantId: string, id: string): Promise<DocumentRecord | null>
  create(record: DocumentRecord): Promise<void>
  commit(next: DocumentRecord, expectedVersion: number): Promise<boolean>
  rename(tenantId: string, id: string, name: string): Promise<DocumentRecord | null>
  remove(tenantId: string, id: string): Promise<boolean>
  versions(tenantId: string, id: string): Promise<DocumentVersionMeta[]>
  getVersion(tenantId: string, id: string, version: number): Promise<VersionRecord | null>
}

const stripBlobKey = (record: DocumentRecord): DocumentMeta => {
  const { blobKey: _blobKey, ...meta } = record
  return meta
}

function encodeCursor(record: DocumentRecord): string {
  return Buffer.from(`${record.updatedAt}|${record.id}`, 'utf8').toString('base64url')
}

class MemoryRepository implements Repository {
  private readonly docs = new Map<string, DocumentRecord>()
  private readonly history = new Map<string, VersionRecord[]>()

  async init(): Promise<void> {}
  async close(): Promise<void> {}

  async list(tenantId: string, query: ListQuery): Promise<DocumentListPage & { records: DocumentRecord[] }> {
    const records = [...this.docs.values()]
      .filter((record) => record.tenantId === tenantId)
      .filter((record) => (query.app ? record.appId === query.app : true))
      .filter((record) => (query.q ? record.name.toLowerCase().includes(query.q.toLowerCase()) : true))
      .sort((a, b) => b.updatedAt - a.updatedAt)
    const start = query.cursor
      ? records.findIndex((record) => encodeCursor(record) === query.cursor) + 1
      : 0
    const items = records.slice(start, start + query.limit)
    const next = records[start + query.limit]
    return { items: items.map(stripBlobKey), records: items, ...(next ? { nextCursor: encodeCursor(items[items.length - 1]!) } : {}) }
  }

  async get(tenantId: string, id: string): Promise<DocumentRecord | null> {
    const record = this.docs.get(id)
    return record && record.tenantId === tenantId ? record : null
  }

  async create(record: DocumentRecord): Promise<void> {
    this.docs.set(record.id, { ...record })
    this.history.set(record.id, [versionOf(record)])
  }

  async commit(next: DocumentRecord, expectedVersion: number): Promise<boolean> {
    const current = this.docs.get(next.id)
    if (!current || current.tenantId !== next.tenantId || current.version !== expectedVersion) return false
    this.docs.set(next.id, { ...next })
    this.history.get(next.id)?.push(versionOf(next))
    return true
  }

  async rename(tenantId: string, id: string, name: string): Promise<DocumentRecord | null> {
    const current = await this.get(tenantId, id)
    if (!current) return null
    const next = { ...current, name, updatedAt: Date.now() }
    this.docs.set(id, next)
    return next
  }

  async remove(tenantId: string, id: string): Promise<boolean> {
    if (!(await this.get(tenantId, id))) return false
    this.docs.delete(id)
    this.history.delete(id)
    return true
  }

  async versions(tenantId: string, id: string): Promise<DocumentVersionMeta[]> {
    if (!(await this.get(tenantId, id))) return []
    return (this.history.get(id) ?? [])
      .map((entry) => ({ documentId: id, version: entry.version, sizeBytes: entry.sizeBytes, createdAt: entry.createdAt, createdBy: entry.createdBy }))
      .sort((a, b) => b.version - a.version)
  }

  async getVersion(tenantId: string, id: string, version: number): Promise<VersionRecord | null> {
    if (!(await this.get(tenantId, id))) return null
    return (this.history.get(id) ?? []).find((entry) => entry.version === version) ?? null
  }
}

function versionOf(record: DocumentRecord): VersionRecord {
  return { version: record.version, blobKey: record.blobKey, sizeBytes: record.sizeBytes, createdAt: record.updatedAt, createdBy: record.ownerId }
}

interface SqliteRow {
  id: string
  tenant_id: string
  owner_id: string
  app_id: string
  name: string
  mime: string
  size_bytes: number
  version: number
  blob_key: string
  created_at: number
  updated_at: number
}

function rowToRecord(row: SqliteRow): DocumentRecord {
  return {
    id: row.id,
    tenantId: row.tenant_id,
    ownerId: row.owner_id,
    appId: row.app_id as DocumentMeta['appId'],
    name: row.name,
    mime: row.mime,
    sizeBytes: row.size_bytes,
    version: row.version,
    blobKey: row.blob_key,
    createdAt: row.created_at,
    updatedAt: row.updated_at,
  }
}

/** `DB_DRIVER=sqlite`: the built-in `node:sqlite`, loaded only when chosen. */
class SqliteRepository implements Repository {
  private db: import('node:sqlite').DatabaseSync | null = null

  constructor(private readonly path: string) {}

  async init(): Promise<void> {
    const { DatabaseSync } = await import('node:sqlite')
    await mkdir(dirname(this.path), { recursive: true })
    this.db = new DatabaseSync(this.path)
    this.db.exec(`
      PRAGMA journal_mode = WAL;
      CREATE TABLE IF NOT EXISTS documents (
        id TEXT PRIMARY KEY, tenant_id TEXT NOT NULL, owner_id TEXT NOT NULL, app_id TEXT NOT NULL,
        name TEXT NOT NULL, mime TEXT NOT NULL, size_bytes INTEGER NOT NULL, version INTEGER NOT NULL,
        blob_key TEXT NOT NULL, created_at INTEGER NOT NULL, updated_at INTEGER NOT NULL
      );
      CREATE INDEX IF NOT EXISTS documents_tenant_app ON documents (tenant_id, app_id, updated_at DESC, id DESC);
      CREATE TABLE IF NOT EXISTS document_versions (
        document_id TEXT NOT NULL, version INTEGER NOT NULL, blob_key TEXT NOT NULL,
        size_bytes INTEGER NOT NULL, created_at INTEGER NOT NULL, created_by TEXT NOT NULL,
        PRIMARY KEY (document_id, version)
      );
    `)
  }

  async close(): Promise<void> {
    this.db?.close()
    this.db = null
  }

  private get dbh(): import('node:sqlite').DatabaseSync {
    if (!this.db) throw new Error('SqliteRepository 未初始化')
    return this.db
  }

  async list(tenantId: string, query: ListQuery): Promise<DocumentListPage & { records: DocumentRecord[] }> {
    const where = ['tenant_id = ?']
    const params: Array<string | number> = [tenantId]
    if (query.app) {
      where.push('app_id = ?')
      params.push(query.app)
    }
    if (query.q) {
      where.push('name LIKE ?')
      params.push(`%${query.q}%`)
    }
    const rows = this.dbh
      .prepare(`SELECT * FROM documents WHERE ${where.join(' AND ')} ORDER BY updated_at DESC, id DESC LIMIT ? OFFSET ?`)
      .all(...params, query.limit + 1, 0) as unknown as SqliteRow[]
    const records = rows.slice(0, query.limit).map(rowToRecord)
    return { items: records.map(stripBlobKey), records, ...(rows.length > query.limit ? { nextCursor: encodeCursor(records[records.length - 1]!) } : {}) }
  }

  async get(tenantId: string, id: string): Promise<DocumentRecord | null> {
    const row = this.dbh.prepare('SELECT * FROM documents WHERE id = ? AND tenant_id = ?').get(id, tenantId) as unknown as SqliteRow | undefined
    return row ? rowToRecord(row) : null
  }

  async create(record: DocumentRecord): Promise<void> {
    this.dbh.exec('BEGIN IMMEDIATE')
    try {
      this.dbh
        .prepare(`INSERT INTO documents (id, tenant_id, owner_id, app_id, name, mime, size_bytes, version, blob_key, created_at, updated_at)
                  VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`)
        .run(record.id, record.tenantId, record.ownerId, record.appId, record.name, record.mime, record.sizeBytes, record.version, record.blobKey, record.createdAt, record.updatedAt)
      this.insertVersion(record)
      this.dbh.exec('COMMIT')
    } catch (error) {
      this.dbh.exec('ROLLBACK')
      throw error
    }
  }

  private insertVersion(record: DocumentRecord): void {
    this.dbh
      .prepare('INSERT INTO document_versions (document_id, version, blob_key, size_bytes, created_at, created_by) VALUES (?, ?, ?, ?, ?, ?)')
      .run(record.id, record.version, record.blobKey, record.sizeBytes, record.updatedAt, record.ownerId)
  }

  async commit(next: DocumentRecord, expectedVersion: number): Promise<boolean> {
    this.dbh.exec('BEGIN IMMEDIATE')
    try {
      const result = this.dbh
        .prepare('UPDATE documents SET version = ?, blob_key = ?, size_bytes = ?, updated_at = ? WHERE id = ? AND tenant_id = ? AND version = ?')
        .run(next.version, next.blobKey, next.sizeBytes, next.updatedAt, next.id, next.tenantId, expectedVersion)
      if (Number(result.changes) !== 1) {
        this.dbh.exec('ROLLBACK')
        return false
      }
      this.insertVersion(next)
      this.dbh.exec('COMMIT')
      return true
    } catch (error) {
      this.dbh.exec('ROLLBACK')
      throw error
    }
  }

  async rename(tenantId: string, id: string, name: string): Promise<DocumentRecord | null> {
    const result = this.dbh.prepare('UPDATE documents SET name = ?, updated_at = ? WHERE id = ? AND tenant_id = ?').run(name, Date.now(), id, tenantId)
    return Number(result.changes) === 1 ? this.get(tenantId, id) : null
  }

  async remove(tenantId: string, id: string): Promise<boolean> {
    this.dbh.exec('BEGIN IMMEDIATE')
    try {
      const result = this.dbh.prepare('DELETE FROM documents WHERE id = ? AND tenant_id = ?').run(id, tenantId)
      if (Number(result.changes) !== 1) {
        this.dbh.exec('ROLLBACK')
        return false
      }
      this.dbh.prepare('DELETE FROM document_versions WHERE document_id = ?').run(id)
      this.dbh.exec('COMMIT')
      return true
    } catch (error) {
      this.dbh.exec('ROLLBACK')
      throw error
    }
  }

  async versions(tenantId: string, id: string): Promise<DocumentVersionMeta[]> {
    if (!(await this.get(tenantId, id))) return []
    const rows = this.dbh
      .prepare('SELECT version, size_bytes, created_at, created_by FROM document_versions WHERE document_id = ? ORDER BY version DESC')
      .all(id) as unknown as Array<{ version: number; size_bytes: number; created_at: number; created_by: string }>
    return rows.map((row) => ({ documentId: id, version: row.version, sizeBytes: row.size_bytes, createdAt: row.created_at, createdBy: row.created_by }))
  }

  async getVersion(tenantId: string, id: string, version: number): Promise<VersionRecord | null> {
    if (!(await this.get(tenantId, id))) return null
    const row = this.dbh
      .prepare('SELECT version, blob_key, size_bytes, created_at, created_by FROM document_versions WHERE document_id = ? AND version = ?')
      .get(id, version) as unknown as { version: number; blob_key: string; size_bytes: number; created_at: number; created_by: string } | undefined
    return row ? { version: row.version, blobKey: row.blob_key, sizeBytes: row.size_bytes, createdAt: row.created_at, createdBy: row.created_by } : null
  }
}

// ---------------------------------------------------------------- blobs

interface BlobStore {
  put(key: string, bytes: Uint8Array): Promise<void>
  get(key: string): Promise<Uint8Array | null>
  delete(key: string): Promise<void>
}

class MemoryBlobStore implements BlobStore {
  private readonly blobs = new Map<string, Uint8Array>()
  async put(key: string, bytes: Uint8Array): Promise<void> {
    this.blobs.set(key, bytes)
  }
  async get(key: string): Promise<Uint8Array | null> {
    return this.blobs.get(key) ?? null
  }
  async delete(key: string): Promise<void> {
    this.blobs.delete(key)
  }
}

class LocalBlobStore implements BlobStore {
  private readonly root: string
  constructor(root: string) {
    this.root = resolve(root)
  }
  private pathOf(key: string): string {
    const path = resolve(join(this.root, normalize(key)))
    if (path !== this.root && !path.startsWith(this.root + '/')) throw new Error(`非法的 blob key：${key}`)
    return path
  }
  async put(key: string, bytes: Uint8Array): Promise<void> {
    const path = this.pathOf(key)
    await mkdir(dirname(path), { recursive: true })
    await writeFile(path, bytes)
  }
  async get(key: string): Promise<Uint8Array | null> {
    try {
      return new Uint8Array(await readFile(this.pathOf(key)))
    } catch (error) {
      if ((error as NodeJS.ErrnoException).code === 'ENOENT') return null
      throw error
    }
  }
  async delete(key: string): Promise<void> {
    await rm(this.pathOf(key), { force: true })
  }
}

// ---------------------------------------------------------------- auth

const SESSION_COOKIE = 'genoffice_session'
const CSRF_COOKIE = 'genoffice_csrf'
const CSRF_HEADER = 'x-genoffice-csrf'

interface TokenPayload extends HostSession {
  exp: number
}

function parseCookies(header: string | undefined): Record<string, string> {
  const out: Record<string, string> = {}
  for (const part of (header ?? '').split(';')) {
    const eq = part.indexOf('=')
    if (eq < 0) continue
    out[part.slice(0, eq).trim()] = decodeURIComponent(part.slice(eq + 1).trim())
  }
  return out
}

function safeEqual(a: string, b: string): boolean {
  const left = Buffer.from(a)
  const right = Buffer.from(b)
  return left.length === right.length && timingSafeEqual(left, right)
}

class SessionAuth {
  constructor(private readonly config: ApiConfig) {}

  private sign(payload: TokenPayload): string {
    const body = Buffer.from(JSON.stringify(payload)).toString('base64url')
    const signature = createHmac('sha256', this.config.sessionSecret).update(body).digest('base64url')
    return `${body}.${signature}`
  }

  private verify(token: string): TokenPayload | null {
    const dot = token.lastIndexOf('.')
    if (dot <= 0) return null
    const body = token.slice(0, dot)
    const expected = createHmac('sha256', this.config.sessionSecret).update(body).digest('base64url')
    if (!safeEqual(token.slice(dot + 1), expected)) return null
    try {
      const payload = JSON.parse(Buffer.from(body, 'base64url').toString('utf8')) as TokenPayload
      if (payload.exp < Date.now()) return null
      return payload
    } catch {
      return null
    }
  }

  resolve(req: IncomingMessage): { session: HostSession; source: 'cookie' | 'header' } | null {
    const headerUser = this.header(req, this.config.proxyHeaders.user)
    if (this.config.authMode === 'proxy' && headerUser) {
      return {
        session: {
          tenantId: this.header(req, this.config.proxyHeaders.tenant) ?? this.config.devTenant,
          userId: headerUser,
          displayName: this.header(req, this.config.proxyHeaders.name) ?? headerUser,
          mode: 'proxy',
        },
        source: 'header',
      }
    }
    const token = parseCookies(req.headers.cookie)[SESSION_COOKIE]
    if (!token) return null
    const payload = this.verify(token)
    if (!payload) return null
    const { exp: _exp, ...session } = payload
    return { session, source: 'cookie' }
  }

  private header(req: IncomingMessage, name: string): string | null {
    const value = req.headers[name]
    return typeof value === 'string' && value !== '' ? value : null
  }

  devSession(): HostSession {
    return { tenantId: this.config.devTenant, userId: this.config.devUser, displayName: this.config.devDisplayName, mode: 'dev' }
  }

  issue(session: HostSession): string[] {
    const token = this.sign({ ...session, exp: Date.now() + this.config.sessionTtlMs })
    const csrf = randomBytes(24).toString('base64url')
    const maxAge = Math.floor(this.config.sessionTtlMs / 1000)
    return [
      `${SESSION_COOKIE}=${encodeURIComponent(token)}; Path=/; HttpOnly; SameSite=Lax; Max-Age=${maxAge}`,
      `${CSRF_COOKIE}=${csrf}; Path=/; SameSite=Lax; Max-Age=${maxAge}`,
    ]
  }

  clear(): string[] {
    return [`${SESSION_COOKIE}=; Path=/; HttpOnly; SameSite=Lax; Max-Age=0`, `${CSRF_COOKIE}=; Path=/; SameSite=Lax; Max-Age=0`]
  }

  csrfOk(req: IncomingMessage): boolean {
    const header = req.headers[CSRF_HEADER]
    const fromHeader = typeof header === 'string' ? header : Array.isArray(header) ? header[0] : null
    const fromCookie = parseCookies(req.headers.cookie)[CSRF_COOKIE]
    return Boolean(fromHeader && fromCookie && safeEqual(fromHeader, fromCookie))
  }
}

// ---------------------------------------------------------------- documents

class DocumentService {
  constructor(
    private readonly repo: Repository,
    private readonly blobs: BlobStore,
    private readonly config: ApiConfig,
  ) {}

  private assertSize(bytes: Uint8Array): void {
    if (bytes.byteLength > this.config.maxDocumentBytes) {
      throw tooLarge(`文档超过上限 ${Math.floor(this.config.maxDocumentBytes / (1024 * 1024))} MB`)
    }
  }

  private async require(session: HostSession, id: string): Promise<DocumentRecord> {
    const record = await this.repo.get(session.tenantId, id)
    if (!record) throw notFound()
    return record
  }

  async list(session: HostSession, query: { app?: string; q?: string; limit?: number }): Promise<DocumentListPage> {
    const limit = Math.min(Math.max(query.limit ?? 50, 1), 200)
    const page = await this.repo.list(session.tenantId, { ...query, limit })
    return page.nextCursor ? { items: page.items, nextCursor: page.nextCursor } : { items: page.items }
  }

  async get(session: HostSession, id: string): Promise<DocumentMeta> {
    return stripBlobKey(await this.require(session, id))
  }

  async create(session: HostSession, request: { name: string; appId?: string; bytes: Uint8Array; mime?: string }): Promise<DocumentMeta> {
    this.assertSize(request.bytes)
    const name = sanitizeDocumentName(request.name)
    if (!isValidDocumentName(name)) throw badRequest('文件名不合法')
    const app = request.appId ? hostApp(request.appId) : appForDocumentName(name)
    if (!app) throw badRequest(`不支持的文档类型：${extensionOf(name) || name}`)
    if (!app.extensions.includes(extensionOf(name))) throw badRequest(`${app.name} 不接受 .${extensionOf(name)} 文件`)

    const id = `doc_${randomUUID().replaceAll('-', '').slice(0, 20)}`
    const now = Date.now()
    const record: DocumentRecord = {
      id,
      tenantId: session.tenantId,
      ownerId: session.userId,
      appId: app.id,
      name,
      mime: request.mime && request.mime !== 'application/octet-stream' ? request.mime : mimeForDocumentName(name),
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

  async readContent(session: HostSession, id: string): Promise<{ meta: DocumentMeta; bytes: Uint8Array }> {
    const record = await this.require(session, id)
    const bytes = await this.blobs.get(record.blobKey)
    if (!bytes) throw notFound('文档内容已丢失')
    return { meta: stripBlobKey(record), bytes }
  }

  async save(session: HostSession, id: string, expectedVersion: number, bytes: Uint8Array, mime?: string): Promise<DocumentMeta> {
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
    if (!(await this.repo.commit(next, expectedVersion))) {
      await this.blobs.delete(next.blobKey)
      throw conflict()
    }
    return stripBlobKey(next)
  }

  async rename(session: HostSession, id: string, name: string): Promise<DocumentMeta> {
    const clean = sanitizeDocumentName(name)
    if (!isValidDocumentName(clean)) throw badRequest('文件名不合法')
    if (!appForDocumentName(clean)) throw badRequest('不支持的文档类型')
    const renamed = await this.repo.rename(session.tenantId, id, clean)
    if (!renamed) throw notFound()
    return stripBlobKey(renamed)
  }

  async remove(session: HostSession, id: string): Promise<void> {
    await this.require(session, id)
    const versions = await this.repo.versions(session.tenantId, id)
    if (!(await this.repo.remove(session.tenantId, id))) throw notFound()
    for (const version of versions) {
      const stored = await this.repo.getVersion(session.tenantId, id, version.version)
      if (stored) await this.blobs.delete(stored.blobKey)
    }
  }

  async versions(session: HostSession, id: string): Promise<DocumentVersionMeta[]> {
    await this.require(session, id)
    return this.repo.versions(session.tenantId, id)
  }

  async readVersion(session: HostSession, id: string, version: number): Promise<{ meta: DocumentMeta; bytes: Uint8Array }> {
    const meta = stripBlobKey(await this.require(session, id))
    const stored = await this.repo.getVersion(session.tenantId, id, version)
    if (!stored) throw notFound('版本不存在')
    const bytes = await this.blobs.get(stored.blobKey)
    if (!bytes) throw notFound('版本内容已丢失')
    return { meta: { ...meta, version }, bytes }
  }

  async seed(session: HostSession, path: string): Promise<DocumentMeta | null> {
    const existing = await this.repo.list(session.tenantId, { limit: 1 })
    if (existing.items.length > 0) return null
    return this.create(session, { name: '欢迎使用 GenOffice.docx', appId: 'docs', bytes: new Uint8Array(await readFile(path)) })
  }

  private blobKey(tenantId: string, id: string, version: number): string {
    return `${tenantId}/${id}/v${version}-${randomUUID().slice(0, 8)}`
  }
}

// ---------------------------------------------------------------- static

const MIME: Record<string, string> = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'text/javascript; charset=utf-8',
  '.mjs': 'text/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.json': 'application/json; charset=utf-8',
  '.svg': 'image/svg+xml',
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.gif': 'image/gif',
  '.webp': 'image/webp',
  '.ico': 'image/x-icon',
  '.woff': 'font/woff',
  '.woff2': 'font/woff2',
  '.ttf': 'font/ttf',
  '.otf': 'font/otf',
  '.wasm': 'application/wasm',
  '.map': 'application/json; charset=utf-8',
  '.pdf': 'application/pdf',
  '.mp4': 'video/mp4',
  '.webm': 'video/webm',
}

class StaticHost {
  private readonly root: string
  constructor(webRoot: string) {
    this.root = resolve(webRoot)
  }

  async handle(req: IncomingMessage, res: ServerResponse, url: URL): Promise<boolean> {
    if (req.method !== 'GET' && req.method !== 'HEAD') return false
    if (url.pathname.startsWith('/api/')) return false
    const pathname = decodeURIComponent(url.pathname)
    const segments = pathname.split('/').filter(Boolean)
    const app = HOST_APPS.find((candidate) => candidate.id === segments[0])
    if (app && segments.length === 1 && !pathname.endsWith('/')) {
      res.writeHead(308, { location: `${url.pathname}/${url.search}` })
      res.end()
      return true
    }
    const rootDir = join(this.root, app ? app.id : 'portal')
    const relative = app ? segments.slice(1) : segments
    const file = await this.resolveFile(rootDir, relative)
    if (!file) return false
    const info = await stat(file)
    res.writeHead(200, {
      'content-type': MIME[extname(file).toLowerCase()] ?? 'application/octet-stream',
      'content-length': String(info.size),
      'cache-control': isHashed(relative) ? 'public, max-age=31536000, immutable' : 'no-cache',
      'x-content-type-options': 'nosniff',
    })
    if (req.method === 'HEAD') {
      res.end()
      return true
    }
    createReadStream(file).pipe(res)
    return true
  }

  private async resolveFile(rootDir: string, segments: string[]): Promise<string | null> {
    const root = resolve(rootDir)
    const target = resolve(join(root, ...segments))
    if (target !== root && !target.startsWith(root + '/')) return null
    const direct = await stat(target).catch(() => null)
    if (direct?.isFile()) return target
    const index = resolve(join(target, 'index.html'))
    if ((await stat(index).catch(() => null))?.isFile()) return index
    const shell = resolve(join(root, 'index.html'))
    if (!extname(target) && (await stat(shell).catch(() => null))?.isFile()) return shell
    return null
  }
}

function isHashed(segments: string[]): boolean {
  return /[-.][0-9a-f]{8,}\.[a-z0-9]+$/i.test(segments[segments.length - 1] ?? '')
}

// ---------------------------------------------------------------- http

export interface ApiServerOptions {
  config: ApiConfig
  repo?: Repository
  blobs?: BlobStore
}

export interface ApiServer {
  server: Server
  repo: Repository
  blobs: BlobStore
  documents: DocumentService
  auth: SessionAuth
  config: ApiConfig
}

export function createApiServer(options: ApiServerOptions): ApiServer {
  const config = options.config
  const repo = options.repo ?? (options.blobs ? new MemoryRepository() : createRepository(config))
  const blobs = options.blobs ?? createBlobStore(config)
  const documents = new DocumentService(repo, blobs, config)
  const auth = new SessionAuth(config)
  const staticHost = new StaticHost(config.webRoot)

  const server = createServer((req, res) => {
    void handle(req, res).catch((error: unknown) => {
      const failure = error instanceof ApiError ? error : new ApiError(500, 'internal', error instanceof Error ? error.message : String(error))
      if (!res.headersSent) sendJson(res, failure.status, { error: { code: failure.code, message: failure.message } })
      else res.end()
    })
  })

  async function handle(req: IncomingMessage, res: ServerResponse): Promise<void> {
    const url = new URL(req.url ?? '/', `http://${req.headers.host ?? 'localhost'}`)
    res.setHeader('x-content-type-options', 'nosniff')
    res.setHeader('referrer-policy', 'same-origin')

    if (url.pathname === '/healthz') {
      sendJson(res, 200, { ok: true, db: config.dbDriver, blobs: config.blobDriver, auth: config.authMode })
      return
    }
    if (url.pathname === '/api/apps' && req.method === 'GET') {
      // 只列出确实已经构建并部署的编辑器
      const apps = HOST_APPS.filter((app) => existsSync(join(config.webRoot, app.id, 'index.html')))
      sendJson(res, 200, { apps })
      return
    }
    if (url.pathname.startsWith('/api/')) {
      await handleApi(req, res, url)
      return
    }
    if (await staticHost.handle(req, res, url)) return
    res.writeHead(404, { 'content-type': 'text/plain; charset=utf-8' })
    res.end('404 Not Found')
  }

  async function handleApi(req: IncomingMessage, res: ServerResponse, url: URL): Promise<void> {
    const method = req.method ?? 'GET'
    const path = url.pathname

    if (path === '/api/auth/login' && method === 'POST') {
      const body = await readJson<{ tenantId?: string; userId?: string; displayName?: string }>(req)
      const resolved = auth.resolve(req)
      const session: HostSession =
        resolved?.session ??
        (config.authMode === 'proxy'
          ? (() => {
              throw unauthorized('代理未提供身份')
            })()
          : {
              tenantId: sanitizeId(body.tenantId) ?? config.devTenant,
              userId: sanitizeId(body.userId) ?? config.devUser,
              displayName: body.displayName?.trim() || config.devDisplayName,
              mode: 'dev',
            })
      res.setHeader('set-cookie', auth.issue(session))
      sendJson(res, 200, session)
      return
    }

    const resolved = resolveSession(req, res)
    if (method !== 'GET' && method !== 'HEAD' && resolved.source === 'cookie' && !auth.csrfOk(req)) throw csrfRejected()
    const session = resolved.session

    if (path === '/api/me' && method === 'GET') {
      sendJson(res, 200, session)
      return
    }
    if (path === '/api/auth/logout' && method === 'POST') {
      res.setHeader('set-cookie', auth.clear())
      res.writeHead(204)
      res.end()
      return
    }
    if (path === '/api/documents') {
      if (method === 'GET') {
        sendJson(res, 200, await documents.list(session, {
          app: url.searchParams.get('app') ?? undefined,
          q: url.searchParams.get('q') ?? undefined,
          limit: url.searchParams.get('limit') ? Number(url.searchParams.get('limit')) : undefined,
        }))
        return
      }
      if (method === 'POST') {
        const name = url.searchParams.get('name')
        if (!name) throw badRequest('缺少 name 参数')
        sendJson(res, 201, await documents.create(session, {
          name,
          appId: url.searchParams.get('app') ?? undefined,
          bytes: await readBytes(req, config.maxDocumentBytes),
          mime: contentType(req) ?? undefined,
        }))
        return
      }
      throw new ApiError(405, 'method-not-allowed', '不支持的方法')
    }

    const match = /^\/api\/documents\/([^/]+)(?:\/(content|versions)(?:\/(\d+)\/content)?)?$/.exec(path)
    if (!match) throw notFound('接口不存在')
    const id = decodeURIComponent(match[1]!)
    const sub = match[2]
    const versionNumber = match[3] ? Number(match[3]) : null

    if (!sub) {
      if (method === 'GET') return sendJson(res, 200, await documents.get(session, id))
      if (method === 'PATCH') {
        const body = await readJson<{ name?: string }>(req)
        if (typeof body.name !== 'string') throw badRequest('缺少 name 字段')
        return sendJson(res, 200, await documents.rename(session, id, body.name))
      }
      if (method === 'DELETE') {
        await documents.remove(session, id)
        res.writeHead(204)
        res.end()
        return
      }
      throw new ApiError(405, 'method-not-allowed', '不支持的方法')
    }

    if (sub === 'versions' && versionNumber === null) {
      sendJson(res, 200, await documents.versions(session, id))
      return
    }
    if (sub === 'versions' && versionNumber !== null) {
      const { bytes, meta } = await documents.readVersion(session, id, versionNumber)
      sendBytes(req, res, bytes, meta)
      return
    }
    if (method === 'GET' || method === 'HEAD') {
      const { bytes, meta } = await documents.readContent(session, id)
      sendBytes(req, res, bytes, meta)
      return
    }
    if (method === 'PUT') {
      if (!header(req, 'if-match')) throw new ApiError(428, 'precondition-required', '保存需要 If-Match 版本号')
      const expected = parseEtagVersion(header(req, 'if-match')) ?? -1
      const meta = await documents.save(session, id, expected, await readBytes(req, config.maxDocumentBytes), contentType(req) ?? undefined)
      sendJson(res, 200, meta, { etag: documentEtag(meta.version) })
      return
    }
    throw new ApiError(405, 'method-not-allowed', '不支持的方法')
  }

  function resolveSession(req: IncomingMessage, res: ServerResponse): { session: HostSession; source: 'cookie' | 'header' } {
    const resolved = auth.resolve(req)
    if (resolved) return resolved
    if (config.authMode === 'dev') {
      const session = auth.devSession()
      res.setHeader('set-cookie', auth.issue(session))
      return { session, source: 'cookie' }
    }
    throw unauthorized()
  }

  return { server, repo, blobs, documents, auth, config }
}

function createRepository(config: ApiConfig): Repository {
  return config.dbDriver === 'memory' ? new MemoryRepository() : new SqliteRepository(config.sqlitePath)
}

function createBlobStore(config: ApiConfig): BlobStore {
  return config.blobDriver === 'memory' ? new MemoryBlobStore() : new LocalBlobStore(config.blobDir)
}

function sanitizeId(value: string | undefined): string | null {
  if (typeof value !== 'string') return null
  const trimmed = value.trim()
  return /^[\w.@-]{1,64}$/.test(trimmed) ? trimmed : null
}

function contentType(req: IncomingMessage): string | null {
  const value = req.headers['content-type']
  return typeof value === 'string' && value !== '' ? value : null
}

function header(req: IncomingMessage, name: string): string | null {
  const value = req.headers[name]
  return typeof value === 'string' ? value : Array.isArray(value) ? (value[0] ?? null) : null
}

function sendJson(res: ServerResponse, status: number, body: unknown, headers?: Record<string, string>): void {
  const payload = Buffer.from(JSON.stringify(body), 'utf8')
  res.writeHead(status, {
    'content-type': 'application/json; charset=utf-8',
    'content-length': String(payload.length),
    'cache-control': 'no-store',
    ...(headers ?? {}),
  })
  res.end(payload)
}

async function readBytes(req: IncomingMessage, limit: number): Promise<Uint8Array> {
  const declared = Number(header(req, 'content-length') ?? '0')
  if (Number.isFinite(declared) && declared > limit) throw tooLarge(`请求体超过上限 ${Math.floor(limit / (1024 * 1024))} MB`)
  const chunks: Buffer[] = []
  let total = 0
  for await (const chunk of req) {
    const buffer = Buffer.isBuffer(chunk) ? chunk : Buffer.from(chunk as ArrayBuffer)
    total += buffer.length
    if (total > limit) throw tooLarge(`请求体超过上限 ${Math.floor(limit / (1024 * 1024))} MB`)
    chunks.push(buffer)
  }
  return new Uint8Array(Buffer.concat(chunks))
}

async function readJson<T>(req: IncomingMessage): Promise<T> {
  const bytes = await readBytes(req, 1024 * 1024)
  if (bytes.byteLength === 0) return {} as T
  try {
    return JSON.parse(Buffer.from(bytes).toString('utf8')) as T
  } catch {
    throw badRequest('请求体不是合法的 JSON')
  }
}

function sendBytes(req: IncomingMessage, res: ServerResponse, bytes: Uint8Array, meta: DocumentMeta): void {
  const total = bytes.byteLength
  const range = parseRange(header(req, 'range'), total)
  const headers: Record<string, string> = {
    'content-type': meta.mime,
    etag: documentEtag(meta.version),
    'accept-ranges': 'bytes',
    'cache-control': 'no-store',
    'x-genoffice-app': meta.appId,
    'x-genoffice-name': encodeURIComponent(meta.name),
    'x-genoffice-tenant': meta.tenantId,
    'x-genoffice-owner': meta.ownerId,
    'content-disposition': `inline; filename*=UTF-8''${encodeURIComponent(meta.name)}`,
  }
  if (range) {
    const slice = bytes.subarray(range.start, range.end + 1)
    res.writeHead(206, { ...headers, 'content-range': `bytes ${range.start}-${range.end}/${total}`, 'content-length': String(slice.length) })
    res.end(req.method === 'HEAD' ? undefined : Buffer.from(slice))
    return
  }
  res.writeHead(200, { ...headers, 'content-length': String(total) })
  res.end(req.method === 'HEAD' ? undefined : Buffer.from(bytes))
}

function parseRange(value: string | null, total: number): { start: number; end: number } | null {
  if (!value) return null
  const match = /^bytes=(\d*)-(\d*)$/.exec(value.trim())
  if (!match) return null
  const [, rawStart, rawEnd] = match
  if (rawStart === '' && rawEnd === '') return null
  let start = rawStart === '' ? total - Number(rawEnd) : Number(rawStart)
  let end = rawStart === '' || rawEnd === '' ? total - 1 : Number(rawEnd)
  if (!Number.isFinite(start) || !Number.isFinite(end)) return null
  start = Math.max(0, start)
  end = Math.min(total - 1, end)
  return start > end || start >= total ? null : { start, end }
}
