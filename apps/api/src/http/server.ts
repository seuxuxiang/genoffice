import { randomUUID } from 'node:crypto'
import { createServer, type IncomingMessage, type Server, type ServerResponse } from 'node:http'
import type { HostRpcRequest, RequestContext } from '@genoffice/host-contract'
import {
  STATE_COOKIE,
  headerValue,
  readCookie,
  serializeCookie,
  type AuthService,
  type Headers,
} from '../auth.js'
import type { BlobStore } from '../blob-store.js'
import type { ApiConfig } from '../config.js'
import {
  ApiError,
  badRequest,
  isApiError,
  notFound,
  payloadTooLarge,
  preconditionRequired,
  unauthorized,
  VersionConflictError,
} from '../errors.js'
import { assertSafeId } from '../ids.js'
import type { DocumentRepository } from '../repository.js'
import { dispatchRpc } from '../rpc.js'
import { clampLimit, normalizeMime, normalizeName } from '../store-utils.js'
import { serveStatic } from './static.js'

export interface ApiServerOptions {
  config: ApiConfig
  store: DocumentRepository
  blobs: BlobStore
  auth: AuthService
  logger?: (message: string) => void
}

export interface ApiServerHandle {
  server: Server
  close(): Promise<void>
}

const MUTATING = new Set(['POST', 'PUT', 'PATCH', 'DELETE'])

export function createApiServer(options: ApiServerOptions): ApiServerHandle {
  const { config, store, blobs, auth } = options
  const log = options.logger ?? (() => {})
  const seenPrincipals = new Set<string>()

  const server = createServer((req, res) => {
    void handle(req, res).catch((error: unknown) => fail(res, error, log))
  })

  async function handle(req: IncomingMessage, res: ServerResponse): Promise<void> {
    const method = (req.method ?? 'GET').toUpperCase()
    const url = new URL(req.url ?? '/', config.publicBaseUrl)
    const pathname = url.pathname
    const headers = req.headers as Headers

    applyCors(req, res)

    if (method === 'OPTIONS') {
      res.statusCode = 204
      res.end()
      return
    }

    if (pathname === '/healthz') {
      if (method !== 'GET' && method !== 'HEAD') throw notFound('route not found')
      // Render/FunctionWeb probe: any 200 means the process is up
      sendJson(res, 200, { ok: true, service: 'genoffice-api', auth: auth.metadata().mode })
      return
    }

    // ---- unauthenticated auth endpoints ----
    if (pathname === '/api/auth/config' && method === 'GET') {
      sendJson(res, 200, auth.metadata())
      return
    }

    if (pathname === '/api/auth/session' && method === 'POST') {
      const body = await readJson(req)
      const token = typeof body.token === 'string' ? body.token : ''
      if (!token) throw badRequest('token is required')
      const session = await auth.createSession(token)
      setCookies(res, session.cookies)
      sendJson(res, 200, { context: session.context, csrfToken: session.csrfToken })
      return
    }

    if (pathname === '/api/auth/logout' && method === 'POST') {
      setCookies(res, auth.clearSession().cookies)
      res.statusCode = 204
      res.end()
      return
    }

    if (pathname === '/api/auth/oidc/authorize' && method === 'GET') {
      if (!auth.beginLogin) throw notFound('oidc is not configured')
      const login = await auth.beginLogin(url.searchParams.get('returnTo'))
      setCookies(res, login.cookies)
      res.statusCode = 302
      res.setHeader('location', login.redirectUrl)
      res.end()
      return
    }

    if (pathname === '/api/auth/callback' && method === 'GET') {
      if (!auth.completeLogin) throw notFound('oidc is not configured')
      const code = url.searchParams.get('code')
      const state = url.searchParams.get('state')
      if (!code || !state) throw badRequest('code and state are required')
      const result = await auth.completeLogin({
        code,
        state,
        stateCookie: readCookie(headers, STATE_COOKIE),
      })
      setCookies(res, [
        ...result.session.cookies,
        serializeCookie(STATE_COOKIE, '', { maxAge: 0, httpOnly: true }),
      ])
      await ensurePrincipal(result.session.context)
      res.statusCode = 302
      res.setHeader('location', result.returnTo)
      res.end()
      return
    }

    // ---- built web app (same origin as the API) ----
    if (config.webRoot && !pathname.startsWith('/api/') && pathname !== '/api') {
      if (await serveStatic(config.webRoot, pathname, method, res)) return
      if (method === 'GET' || method === 'HEAD') throw notFound('not found')
    }

    // ---- everything below needs an identity ----
    const resolution = await auth.resolve(headers)
    if (!resolution.context) {
      res.setHeader('www-authenticate', 'Bearer realm="genoffice"')
      throw unauthorized()
    }
    if (resolution.via === 'cookie' && MUTATING.has(method)) auth.verifyCsrf(headers)
    const context = resolution.context

    if (pathname.startsWith('/api/documents') || pathname === '/api/me') {
      await ensurePrincipal(context)
    }

    if (pathname === '/api/me' && method === 'GET') {
      sendJson(res, 200, { context, auth: auth.metadata() })
      return
    }

    if (pathname === '/api/rpc' && method === 'POST') {
      const body = await readJson(req)
      try {
        const result = await dispatchRpc(context, body as unknown as HostRpcRequest, {
          store,
          language: 'zh',
        })
        sendJson(res, 200, { ok: true, result })
      } catch (error) {
        if (!isApiError(error)) throw error
        sendJson(res, 200, { ok: false, error: { code: error.code, message: error.message } })
      }
      return
    }

    if (pathname === '/api/documents') {
      if (method === 'GET') {
        const page = await store.listDocuments(context.tenantId, {
          limit: clampLimit(url.searchParams.get('limit')),
          cursor: url.searchParams.get('cursor'),
        })
        sendJson(res, 200, page)
        return
      }
      if (method === 'POST') {
        const bytes = await readBody(req, config.limits.maxDocumentBytes)
        if (bytes.byteLength === 0) throw badRequest('document body is empty')
        const meta = await store.createDocument({
          tenantId: context.tenantId,
          userId: context.userId,
          name: normalizeName(url.searchParams.get('name')),
          mime: normalizeMime(url.searchParams.get('mime') ?? headerValue(headers, 'content-type')),
          bytes,
        })
        res.setHeader('etag', `"v${meta.version}"`)
        res.setHeader('location', `/api/documents/${meta.id}`)
        sendJson(res, 201, { document: meta })
        return
      }
      throw notFound('route not found')
    }

    const documentRoute = /^\/api\/documents\/([^/]+)(\/[a-z]+)?$/.exec(pathname)
    if (!documentRoute) throw notFound('route not found')
    const documentId = assertSafeId(documentRoute[1], 'documentId')
    const suffix = documentRoute[2] ?? ''

    if (!suffix) {
      if (method === 'GET') {
        sendJson(res, 200, { document: await store.getDocument(context.tenantId, documentId) })
        return
      }
      if (method === 'PATCH') {
        const body = await readJson(req)
        const meta = await store.renameDocument({
          tenantId: context.tenantId,
          userId: context.userId,
          documentId,
          name: typeof body.name === 'string' ? body.name : '',
        })
        sendJson(res, 200, { document: meta })
        return
      }
      if (method === 'DELETE') {
        await store.softDelete({ tenantId: context.tenantId, userId: context.userId, documentId })
        res.statusCode = 204
        res.end()
        return
      }
      throw notFound('route not found')
    }

    if (suffix === '/versions' && method === 'GET') {
      const versions = await store.listVersions(context.tenantId, documentId)
      sendJson(res, 200, { versions })
      return
    }

    if (suffix !== '/content') throw notFound('route not found')

    if (method === 'GET' || method === 'HEAD') {
      const versionParam = url.searchParams.get('version')
      const version = versionParam ? Number(versionParam) : undefined
      if (versionParam && (!Number.isInteger(version) || (version as number) <= 0)) {
        throw badRequest('version must be a positive integer')
      }
      const ref = await store.getVersion(context.tenantId, documentId, version)
      const head = await store.getDocument(context.tenantId, documentId)
      const etag = `"v${ref.meta.version}"`
      if (headerValue(headers, 'if-none-match') === etag) {
        res.statusCode = 304
        res.setHeader('etag', etag)
        res.end()
        return
      }
      const total = await blobs.size(ref.blobKey)
      const range = parseRange(headerValue(headers, 'range'), total)
      res.setHeader('etag', etag)
      res.setHeader('accept-ranges', 'bytes')
      res.setHeader('content-type', ref.mime)
      res.setHeader('cache-control', 'private, no-cache')
      res.setHeader('x-document-version', String(ref.meta.version))
      res.setHeader(
        'content-disposition',
        `inline; filename*=UTF-8''${encodeURIComponent(ref.name || head.name)}`,
      )
      if (range) {
        const bytes = await blobs.readRange(ref.blobKey, range.start, range.end)
        res.statusCode = 206
        res.setHeader('content-range', `bytes ${range.start}-${range.end - 1}/${total}`)
        res.setHeader('content-length', String(bytes.byteLength))
        if (method === 'HEAD') res.end()
        else res.end(Buffer.from(bytes))
        return
      }
      const bytes = await blobs.read(ref.blobKey)
      res.statusCode = 200
      res.setHeader('content-length', String(bytes.byteLength))
      if (method === 'HEAD') res.end()
      else res.end(Buffer.from(bytes))
      return
    }

    if (method === 'PUT') {
      const ifMatch = parseIfMatch(headerValue(headers, 'if-match'))
      if (ifMatch === null) throw preconditionRequired()
      const bytes = await readBody(req, config.limits.maxDocumentBytes)
      if (bytes.byteLength === 0) throw badRequest('document body is empty')
      const mimeParam = url.searchParams.get('mime') ?? headerValue(headers, 'content-type')
      const meta = await store.putContent({
        tenantId: context.tenantId,
        userId: context.userId,
        documentId,
        ifMatch,
        bytes,
        mime: mimeParam ? normalizeMime(mimeParam) : undefined,
      })
      res.setHeader('etag', `"v${meta.version}"`)
      sendJson(res, 200, { document: meta })
      return
    }

    throw notFound('route not found')
  }

  async function ensurePrincipal(context: RequestContext): Promise<void> {
    const key = `${context.tenantId}\u0000${context.userId}`
    if (seenPrincipals.has(key)) return
    await store.ensurePrincipal(context.tenantId, context.userId, 'owner')
    seenPrincipals.add(key)
  }

  return {
    server,
    close: () =>
      new Promise<void>((resolve, reject) => {
        server.close((error) => (error ? reject(error) : resolve()))
        server.closeAllConnections?.()
      }),
  }
}

function applyCors(req: IncomingMessage, res: ServerResponse): void {
  const origin = req.headers.origin
  if (origin) {
    res.setHeader('access-control-allow-origin', origin)
    res.setHeader('vary', 'origin')
    res.setHeader('access-control-allow-credentials', 'true')
  }
  res.setHeader('access-control-allow-methods', 'GET,HEAD,POST,PUT,PATCH,DELETE,OPTIONS')
  res.setHeader(
    'access-control-allow-headers',
    'content-type, authorization, if-match, if-none-match, range, x-genoffice-tenant, x-genoffice-user, x-genoffice-csrf',
  )
  res.setHeader('access-control-expose-headers', 'etag, content-range, x-document-version, location')
  res.setHeader('access-control-max-age', '600')
}

function sendJson(res: ServerResponse, status: number, body: unknown): void {
  const payload = Buffer.from(JSON.stringify(body))
  res.statusCode = status
  res.setHeader('content-type', 'application/json; charset=utf-8')
  res.setHeader('content-length', String(payload.byteLength))
  res.setHeader('cache-control', 'no-store')
  res.end(payload)
}

function setCookies(res: ServerResponse, cookies: string[]): void {
  if (cookies.length > 0) res.setHeader('set-cookie', cookies)
}

async function readBody(req: IncomingMessage, limit: number): Promise<Uint8Array> {
  const declared = Number(req.headers['content-length'] ?? NaN)
  if (Number.isFinite(declared) && declared > limit) throw payloadTooLarge()
  const chunks: Buffer[] = []
  let total = 0
  for await (const chunk of req) {
    const buffer = Buffer.isBuffer(chunk) ? chunk : Buffer.from(chunk as Uint8Array)
    total += buffer.byteLength
    if (total > limit) throw payloadTooLarge()
    chunks.push(buffer)
  }
  return new Uint8Array(Buffer.concat(chunks))
}

async function readJson(req: IncomingMessage): Promise<Record<string, unknown>> {
  const bytes = await readBody(req, 1024 * 1024)
  if (bytes.byteLength === 0) return {}
  try {
    const parsed = JSON.parse(Buffer.from(bytes).toString('utf8')) as unknown
    if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) throw new Error('not an object')
    return parsed as Record<string, unknown>
  } catch {
    throw badRequest('request body must be a JSON object')
  }
}

function parseIfMatch(value: string | null): number | null {
  if (!value) return null
  const match = /^(?:W\/)?"?v?(\d+)"?$/.exec(value.trim())
  if (!match) return null
  return Number(match[1])
}

function parseRange(
  value: string | null,
  total: number,
): { start: number; end: number } | null {
  if (!value) return null
  const match = /^bytes=(\d*)-(\d*)$/.exec(value.trim())
  if (!match) return null
  const [, rawStart, rawEnd] = match as unknown as [string, string, string]
  if (!rawStart && !rawEnd) return null
  let start: number
  let end: number
  if (!rawStart) {
    const suffix = Number(rawEnd)
    if (!Number.isFinite(suffix) || suffix <= 0) return null
    start = Math.max(0, total - suffix)
    end = total
  } else {
    start = Number(rawStart)
    end = rawEnd ? Math.min(Number(rawEnd) + 1, total) : total
  }
  if (!Number.isFinite(start) || start >= total || start >= end) return null
  return { start, end }
}

function fail(res: ServerResponse, error: unknown, log: (message: string) => void): void {
  if (res.headersSent) {
    res.end()
    return
  }
  if (error instanceof VersionConflictError) {
    res.setHeader('etag', `"v${error.currentVersion}"`)
    sendJson(res, error.status, {
      error: { code: error.code, message: error.message, currentVersion: error.currentVersion },
    })
    return
  }
  if (error instanceof ApiError) {
    sendJson(res, error.status, { error: { code: error.code, message: error.message } })
    return
  }
  const requestId = randomUUID()
  log(`[api] ${requestId} ${(error as Error)?.stack ?? String(error)}`)
  sendJson(res, 500, { error: { code: 'internal_error', message: 'unexpected server error' } })
}
