import { createServer, type IncomingMessage, type Server, type ServerResponse } from 'node:http'
import type { DocumentMeta, HostSession } from '@genoffice/host-contract'
import {
  documentEtag,
  HOST_APPS,
  mimeForDocumentName,
  parseEtagVersion,
} from '@genoffice/host-contract'
import { SessionAuth, type ResolvedSession } from '../auth'
import type { ApiConfig } from '../config'
import type { DocumentService } from '../document-service'
import { ApiError, badRequest, csrfRejected, notFound, unauthorized } from '../errors'
import type { Repository } from '../repository'
import type { StaticHost } from '../static'

export interface ApiServerOptions {
  config: ApiConfig
  documents: DocumentService
  auth: SessionAuth
  staticHost?: StaticHost
}

export function createApiServer(options: ApiServerOptions): Server {
  const { config, documents, auth, staticHost } = options

  const server = createServer((req, res) => {
    void handle(req, res).catch((error: unknown) => {
      const failure =
        error instanceof ApiError
          ? error
          : new ApiError(500, 'internal', error instanceof Error ? error.message : String(error))
      if (!res.headersSent) sendJson(res, failure.status, failure.toPayload())
      else res.end()
    })
  })

  async function handle(req: IncomingMessage, res: ServerResponse): Promise<void> {
    const url = new URL(req.url ?? '/', `http://${req.headers.host ?? 'localhost'}`)
    setSecurityHeaders(res)
    if (url.pathname === '/healthz') {
      sendJson(res, 200, {
        ok: true,
        db: config.dbDriver,
        blobs: config.blobDriver,
        auth: config.authMode,
        apps: HOST_APPS.map((app) => app.id),
      })
      return
    }
    if (url.pathname === '/api' || url.pathname.startsWith('/api/')) {
      await handleApi(req, res, url)
      return
    }
    if (staticHost && (await staticHost.handle(req, res, url))) return
    if (staticHost) {
      res.writeHead(404, { 'content-type': 'text/plain; charset=utf-8' })
      res.end('404 Not Found')
      return
    }
    sendJson(res, 404, { error: { code: 'not-found', message: 'Not Found' } })
  }

  async function handleApi(req: IncomingMessage, res: ServerResponse, url: URL): Promise<void> {
    const method = req.method ?? 'GET'
    const path = url.pathname

    if (path === '/api/auth/login' && method === 'POST') {
      const body = await readJson<{ tenantId?: string; userId?: string; displayName?: string }>(req)
      let session: HostSession
      if (config.authMode === 'proxy') {
        const headerSession = auth.resolve(req)?.session
        if (!headerSession) throw unauthorized('代理未提供身份')
        session = headerSession
      } else {
        session = {
          tenantId: sanitizeId(body.tenantId) ?? config.devTenant,
          userId: sanitizeId(body.userId) ?? config.devUser,
          displayName: body.displayName?.trim() || config.devDisplayName,
          mode: 'dev',
        }
      }
      const { cookies } = auth.issue(session)
      res.setHeader('set-cookie', cookies)
      sendJson(res, 200, session)
      return
    }

    const resolved = resolveSession(req, res)
    if (method !== 'GET' && method !== 'HEAD' && resolved.source === 'cookie' && !auth.csrfOk(req)) {
      throw csrfRejected()
    }
    const session = resolved.session

    if (path === '/api/me' && method === 'GET') {
      sendJson(res, 200, session)
      return
    }
    if (path === '/api/apps' && method === 'GET') {
      sendJson(res, 200, { apps: HOST_APPS })
      return
    }
    if (path === '/api/auth/logout' && method === 'POST') {
      res.setHeader('set-cookie', auth.clear())
      res.writeHead(204)
      res.end()
      return
    }
    if (path === '/api/rpc' && method === 'POST') {
      const body = await readJson<{ method?: string }>(req)
      throw badRequest(`未知的 RPC 方法：${body.method ?? '(空)'}`)
    }

    if (path === '/api/documents') {
      if (method === 'GET') {
        const page = await documents.list(session, {
          app: url.searchParams.get('app') ?? undefined,
          q: url.searchParams.get('q') ?? undefined,
          cursor: url.searchParams.get('cursor') ?? undefined,
          limit: url.searchParams.get('limit') ? Number(url.searchParams.get('limit')) : undefined,
        })
        sendJson(res, 200, page)
        return
      }
      if (method === 'POST') {
        const name = url.searchParams.get('name')
        if (!name) throw badRequest('缺少 name 参数')
        const bytes = await readBytes(req, config.maxDocumentBytes)
        const meta = await documents.create(session, {
          name,
          appId: url.searchParams.get('app') ?? undefined,
          bytes,
          mime: contentTypeOf(req) ?? mimeForDocumentName(name),
        })
        sendJson(res, 201, meta)
        return
      }
      throw new ApiError(405, 'method-not-allowed', '不支持的方法')
    }

    const match = /^\/api\/documents\/([^/]+)(?:\/(content|versions)(?:\/(\d+)\/content)?)?$/.exec(
      path,
    )
    if (!match) throw notFound('接口不存在')
    const id = decodeURIComponent(match[1]!)
    const sub = match[2]
    const versionNumber = match[3] ? Number(match[3]) : null

    if (!sub) {
      if (method === 'GET') {
        sendJson(res, 200, await documents.get(session, id))
        return
      }
      if (method === 'PATCH') {
        const body = await readJson<{ name?: string }>(req)
        if (typeof body.name !== 'string') throw badRequest('缺少 name 字段')
        sendJson(res, 200, await documents.rename(session, id, body.name))
        return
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
      if (method !== 'GET') throw new ApiError(405, 'method-not-allowed', '不支持的方法')
      sendJson(res, 200, await documents.versions(session, id))
      return
    }

    if (sub === 'versions' && versionNumber !== null) {
      if (method !== 'GET') throw new ApiError(405, 'method-not-allowed', '不支持的方法')
      const { bytes, meta } = await documents.readVersionContent(session, id, versionNumber)
      sendBytes(req, res, bytes, {
        ...meta,
        version: versionNumber,
        mime: meta.mime,
      })
      return
    }

    // .../content
    if (method === 'GET' || method === 'HEAD') {
      const { bytes, meta } = await documents.readContent(session, id)
      sendBytes(req, res, bytes, meta)
      return
    }
    if (method === 'PUT') {
      const expected = parseEtagVersion(header(req, 'if-match')) ?? -1
      const bytes = await readBytes(req, config.maxDocumentBytes)
      const meta = await documents.save(
        session,
        id,
        expected,
        bytes,
        contentTypeOf(req) ?? undefined,
      )
      sendJson(res, 200, meta, { etag: documentEtag(meta.version) })
      return
    }
    throw new ApiError(405, 'method-not-allowed', '不支持的方法')
  }

  function resolveSession(req: IncomingMessage, res: ServerResponse): ResolvedSession {
    const resolved = auth.resolve(req)
    if (resolved) return resolved
    if (config.authMode === 'dev') {
      const session = auth.devSession()
      const { cookies } = auth.issue(session)
      res.setHeader('set-cookie', cookies)
      return { session, source: 'cookie' }
    }
    throw unauthorized()
  }

  return server
}

function setSecurityHeaders(res: ServerResponse): void {
  res.setHeader('x-content-type-options', 'nosniff')
  res.setHeader('referrer-policy', 'same-origin')
}

function contentTypeOf(req: IncomingMessage): string | null {
  const value = req.headers['content-type']
  return typeof value === 'string' && value !== '' ? value : null
}

function header(req: IncomingMessage, name: string): string | null {
  const value = req.headers[name]
  return typeof value === 'string' ? value : Array.isArray(value) ? (value[0] ?? null) : null
}

function sanitizeId(value: string | undefined): string | null {
  if (typeof value !== 'string') return null
  const trimmed = value.trim()
  return /^[\w.@-]{1,64}$/.test(trimmed) ? trimmed : null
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
  if (Number.isFinite(declared) && declared > limit) {
    throw new ApiError(413, 'payload-too-large', `请求体超过上限 ${Math.floor(limit / (1024 * 1024))} MB`)
  }
  const chunks: Buffer[] = []
  let total = 0
  for await (const chunk of req) {
    const buffer = Buffer.isBuffer(chunk) ? chunk : Buffer.from(chunk as ArrayBuffer)
    total += buffer.length
    if (total > limit) {
      throw new ApiError(413, 'payload-too-large', `请求体超过上限 ${Math.floor(limit / (1024 * 1024))} MB`)
    }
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

function sendBytes(
  req: IncomingMessage,
  res: ServerResponse,
  bytes: Uint8Array,
  meta: DocumentMeta,
): void {
  const etag = documentEtag(meta.version)
  const total = bytes.byteLength
  const range = parseRange(header(req, 'range'), total)
  const headers: Record<string, string> = {
    'content-type': meta.mime,
    etag,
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
    res.writeHead(206, {
      ...headers,
      'content-range': `bytes ${range.start}-${range.end}/${total}`,
      'content-length': String(slice.length),
    })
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
  if (start > end || start >= total) return null
  return { start, end }
}
