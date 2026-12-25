import { createServer, type IncomingMessage, type Server, type ServerResponse } from 'node:http'
import type { ApiConfig } from '../config.js'
import type { BlobStore } from '../blob-store.js'
import type { DocumentRepository } from '../repository.js'
import {
  ApiError,
  BadRequestError,
  PayloadTooLargeError,
  PreconditionRequiredError,
  VersionConflictError,
} from '../errors.js'
import { assertSafeId } from '../ids.js'
import { dispatchRpc } from '../rpc.js'
import { createAuthService, parseCookies, type AuthService } from '../auth.js'

const DEFAULT_DOCX_MIME =
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
const JSON_BODY_MAX = 1024 * 1024

export interface ApiDeps {
  config: ApiConfig
  store: DocumentRepository
  blobs: BlobStore
  /** tests inject one; production builds it from `config.auth` */
  auth?: AuthService
}

/** RFC 7232 entity tag for an immutable version. */
function versionEtag(version: number): string {
  return `"v${version}"`
}

function parseIfMatch(value: string): number | null {
  // Accept the tags this server emits ("v3") plus a bare "3" from other clients.
  const match = /^(?:W\/)?"?(?:v)?(\d+)"?$/i.exec(value.trim())
  return match ? Number(match[1]) : null
}

interface ByteRange {
  start: number
  end: number
}

function parseRange(value: string | undefined, total: number): ByteRange | 'invalid' | null {
  if (!value) return null
  const match = /^bytes=(\d*)-(\d*)$/.exec(value.trim())
  if (!match) return 'invalid'
  const [, startRaw, endRaw] = match
  if (!startRaw && !endRaw) return 'invalid'

  let start: number
  let end: number
  if (!startRaw) {
    const suffix = Number(endRaw)
    if (!Number.isSafeInteger(suffix) || suffix <= 0) return 'invalid'
    start = Math.max(0, total - suffix)
    end = total - 1
  } else {
    start = Number(startRaw)
    end = endRaw ? Number(endRaw) : total - 1
  }
  if (
    !Number.isSafeInteger(start) ||
    !Number.isSafeInteger(end) ||
    start < 0 ||
    start > end ||
    start >= total
  ) {
    return 'invalid'
  }
  return { start, end: Math.min(end, total - 1) }
}

function contentDisposition(name: string): string {
  const fallback = name.replace(/[^\x20-\x7e]/g, '_').replace(/["\\]/g, '_')
  return `inline; filename="${fallback}"; filename*=UTF-8''${encodeURIComponent(name)}`
}

function header(req: IncomingMessage, name: string): string | undefined {
  const value = req.headers[name]
  return Array.isArray(value) ? value[0] : value
}

function isLocalOrigin(origin: string): boolean {
  try {
    const url = new URL(origin)
    return url.hostname === 'localhost' || url.hostname === '127.0.0.1' || url.hostname === '::1'
  } catch {
    return false
  }
}

/** Returns true when the response is already complete (preflight / rejected origin). */
function applyCors(req: IncomingMessage, res: ServerResponse, config: ApiConfig): boolean {
  const origin = header(req, 'origin')
  if (!origin) return false
  const allowed = config.corsOrigins.includes(origin) || (config.devAuth && isLocalOrigin(origin))
  if (!allowed) {
    if (req.method === 'OPTIONS') {
      res.writeHead(403).end()
      return true
    }
    return false
  }
  res.setHeader('Access-Control-Allow-Origin', origin)
  res.setHeader('Vary', 'Origin')
  res.setHeader('Access-Control-Allow-Credentials', 'true')
  res.setHeader('Access-Control-Allow-Methods', 'GET, POST, PUT, PATCH, DELETE, OPTIONS')
  res.setHeader(
    'Access-Control-Allow-Headers',
    'authorization, content-type, if-match, if-none-match, range, x-genoffice-csrf, x-genoffice-tenant, x-genoffice-user, x-genoffice-document',
  )
  res.setHeader('Access-Control-Expose-Headers', 'etag, content-range, accept-ranges, content-length')
  if (req.method === 'OPTIONS') {
    res.writeHead(204).end()
    return true
  }
  return false
}

async function readBody(req: IncomingMessage, max: number): Promise<Buffer> {
  const chunks: Buffer[] = []
  let size = 0
  for await (const chunk of req) {
    const buffer = Buffer.isBuffer(chunk) ? chunk : Buffer.from(chunk)
    size += buffer.byteLength
    if (size > max) {
      req.destroy()
      throw new PayloadTooLargeError(`body exceeds ${max} bytes`)
    }
    chunks.push(buffer)
  }
  return Buffer.concat(chunks)
}

async function readJson(req: IncomingMessage): Promise<Record<string, unknown>> {
  const body = await readBody(req, JSON_BODY_MAX)
  let value: unknown
  try {
    value = JSON.parse(body.toString('utf8'))
  } catch {
    throw new BadRequestError('invalid JSON')
  }
  if (!value || typeof value !== 'object' || Array.isArray(value)) {
    throw new BadRequestError('JSON object expected')
  }
  return value as Record<string, unknown>
}

function sendJson(
  res: ServerResponse,
  status: number,
  body: unknown,
  extraHeaders: Record<string, string> = {},
): void {
  const text = JSON.stringify(body)
  res.writeHead(status, {
    'content-type': 'application/json; charset=utf-8',
    'content-length': Buffer.byteLength(text),
    'cache-control': 'no-store',
    ...extraHeaders,
  })
  res.end(text)
}

function sendError(res: ServerResponse, err: unknown): void {
  if (res.headersSent) {
    res.destroy()
    return
  }
  if (err instanceof VersionConflictError) {
    sendJson(
      res,
      409,
      {
        error: {
          code: err.code,
          message: err.message,
          currentVersion: err.currentVersion,
        },
      },
      { etag: versionEtag(err.currentVersion) },
    )
    return
  }
  if (err instanceof ApiError) {
    if (err.status === 401) res.setHeader('WWW-Authenticate', 'Bearer')
    sendJson(res, err.status, { error: { code: err.code, message: err.message } })
    return
  }
  console.error('[api] unhandled error', err)
  sendJson(res, 500, { error: { code: 'internal', message: 'internal error' } })
}

/** Absolute callback URL the IdP redirects to; must match the registered value. */
function redirectUriFor(req: IncomingMessage, config: ApiConfig): string {
  if (config.auth.redirectUri) return config.auth.redirectUri
  if (config.publicBaseUrl) return `${config.publicBaseUrl}/api/auth/callback`
  const proto = header(req, 'x-forwarded-proto') ?? 'http'
  const host =
    header(req, 'x-forwarded-host') ?? header(req, 'host') ?? `${config.host}:${config.port}`
  return `${proto}://${host}/api/auth/callback`
}

async function route(
  req: IncomingMessage,
  res: ServerResponse,
  deps: ApiDeps,
  url: URL,
  auth: AuthService,
): Promise<void> {
  const { config, store, blobs } = deps
  const segments = url.pathname.split('/').filter(Boolean)

  if (req.method === 'GET' && segments.length === 1 && segments[0] === 'healthz') {
    sendJson(res, 200, { ok: true })
    return
  }

  if (
    segments.length === 4 &&
    segments[0] === 'api' &&
    segments[1] === 'auth' &&
    segments[2] === 'oidc' &&
    segments[3] === 'authorize'
  ) {
    if (req.method !== 'GET') throw methodNotAllowed(['GET'])
    if (!auth.beginLogin) throw new ApiError(404, 'not_found', 'login flow is not enabled')
    const started = await auth.beginLogin({
      redirectUri: redirectUriFor(req, config),
      returnTo: url.searchParams.get('returnTo') ?? undefined,
    })
    if (started.cookies.length > 0) res.setHeader('Set-Cookie', started.cookies)
    res.writeHead(302, { location: started.location }).end()
    return
  }

  if (segments.length === 3 && segments[0] === 'api' && segments[1] === 'auth') {
    if (segments[2] === 'config') {
      if (req.method !== 'GET') throw methodNotAllowed(['GET'])
      sendJson(res, 200, auth.metadata())
      return
    }
    if (segments[2] === 'callback') {
      if (req.method !== 'GET') throw methodNotAllowed(['GET'])
      if (!auth.completeLogin) throw new ApiError(404, 'not_found', 'login flow is not enabled')
      const completed = await auth.completeLogin({
        code: url.searchParams.get('code') ?? undefined,
        state: url.searchParams.get('state') ?? undefined,
        stateToken: parseCookies(header(req, 'cookie'))['genoffice_oidc_state'],
        error: url.searchParams.get('error') ?? undefined,
        redirectUri: redirectUriFor(req, config),
      })
      if (completed.cookies.length > 0) res.setHeader('Set-Cookie', completed.cookies)
      res.writeHead(302, { location: completed.redirectTo }).end()
      return
    }
    if (segments[2] === 'session') {
      if (req.method !== 'POST') throw methodNotAllowed(['POST'])
      const body = await readJson(req)
      if (typeof body.token !== 'string' || !body.token) {
        throw new BadRequestError('token required')
      }
      const session = await auth.createSession(body.token)
      res.setHeader('Set-Cookie', session.cookies)
      sendJson(res, 200, {
        context: session.result.context,
        csrfToken: session.csrfToken,
      })
      return
    }
    if (segments[2] === 'logout') {
      if (req.method !== 'POST') throw methodNotAllowed(['POST'])
      const cookies = auth.clearSession()
      if (cookies.length > 0) res.setHeader('Set-Cookie', cookies)
      res.writeHead(204).end()
      return
    }
  }

  const authResult = await auth.resolve(req)
  const ctx = authResult.context
  const mutating = !['GET', 'HEAD', 'OPTIONS'].includes(req.method ?? '')
  if (mutating && authResult.method === 'cookie') auth.verifyCsrf(req)
  res.setHeader('x-genoffice-request-id', ctx.requestId)

  if (segments.length === 2 && segments[0] === 'api' && segments[1] === 'me') {
    if (req.method !== 'GET') throw methodNotAllowed(['GET'])
    sendJson(res, 200, ctx)
    return
  }

  if (segments.length === 2 && segments[0] === 'api' && segments[1] === 'rpc') {
    if (req.method !== 'POST') throw methodNotAllowed(['POST'])
    const body = await readJson(req)
    if (typeof body.c !== 'string' || !body.c) throw new BadRequestError('channel required')
    const args = body.a === undefined ? [] : body.a
    if (!Array.isArray(args)) throw new BadRequestError('args must be an array')
    const response = await dispatchRpc(ctx, { c: body.c, a: args }, { store, config })
    sendJson(res, 200, response)
    return
  }

  if (segments[0] !== 'api' || segments[1] !== 'documents') {
    throw new ApiError(404, 'not_found', 'route not found')
  }

  if (segments.length === 2) {
    if (req.method === 'GET') {
      const limit = Number(url.searchParams.get('limit') ?? 50)
      const cursor = url.searchParams.get('cursor') ?? undefined
      sendJson(res, 200, await store.listDocuments(ctx.tenantId, { limit, cursor }))
      return
    }
    if (req.method === 'POST') {
      const name =
        url.searchParams.get('name') ?? header(req, 'x-genoffice-name') ?? 'Untitled.docx'
      const mime =
        url.searchParams.get('mime') ?? header(req, 'content-type')?.split(';')[0] ?? DEFAULT_DOCX_MIME
      const bytes = await readBody(req, config.maxUploadBytes)
      const created = await store.createDocument({
        tenantId: ctx.tenantId,
        userId: ctx.userId,
        name,
        mime,
        bytes,
      })
      sendJson(
        res,
        201,
        { document: created.document },
        {
          location: `/api/documents/${created.document.id}`,
          etag: versionEtag(created.document.version),
        },
      )
      return
    }
    throw methodNotAllowed(['GET', 'POST'])
  }

  const documentId = assertSafeId(segments[2], 'document id')

  if (segments.length === 3) {
    if (req.method === 'GET') {
      const document = await store.getDocument(ctx.tenantId, documentId)
      if (!document) throw new ApiError(404, 'not_found', 'document not found')
      sendJson(res, 200, { document }, { etag: versionEtag(document.version) })
      return
    }
    if (req.method === 'PATCH') {
      const body = await readJson(req)
      if (typeof body.name !== 'string') throw new BadRequestError('name required')
      const document = await store.renameDocument({
        tenantId: ctx.tenantId,
        userId: ctx.userId,
        documentId,
        name: body.name,
      })
      sendJson(res, 200, { document }, { etag: versionEtag(document.version) })
      return
    }
    if (req.method === 'DELETE') {
      await store.softDelete({ tenantId: ctx.tenantId, userId: ctx.userId, documentId })
      res.writeHead(204).end()
      return
    }
    throw methodNotAllowed(['GET', 'PATCH', 'DELETE'])
  }

  if (segments.length === 4 && segments[3] === 'content') {
    if (req.method === 'GET' || req.method === 'HEAD') {
      const versionParam = url.searchParams.get('version')
      const version = versionParam === null ? undefined : Number(versionParam)
      const stored = await store.getVersion(ctx.tenantId, documentId, version)
      const etag = versionEtag(stored.meta.version)

      if (header(req, 'if-none-match') === etag) {
        res.writeHead(304, { etag }).end()
        return
      }

      const total = stored.meta.sizeBytes
      const range = parseRange(header(req, 'range'), total)
      if (range === 'invalid') {
        res.writeHead(416, { 'content-range': `bytes */${total}` }).end()
        return
      }

      const commonHeaders: Record<string, string | number> = {
        'content-type': stored.mime,
        'content-disposition': contentDisposition(stored.name),
        etag,
        'accept-ranges': 'bytes',
        'cache-control': 'private, max-age=0, must-revalidate',
      }

      if (range) {
        const bytes = await blobs.readRange(stored.blobKey, range.start, range.end)
        res.writeHead(206, {
          ...commonHeaders,
          'content-range': `bytes ${range.start}-${range.end}/${total}`,
          'content-length': bytes.byteLength,
        })
        if (req.method === 'HEAD') res.end()
        else res.end(bytes)
        return
      }

      const bytes = await blobs.read(stored.blobKey)
      res.writeHead(200, {
        ...commonHeaders,
        'content-length': bytes.byteLength,
      })
      if (req.method === 'HEAD') res.end()
      else res.end(bytes)
      return
    }

    if (req.method === 'PUT') {
      const rawIfMatch = header(req, 'if-match')
      if (!rawIfMatch) throw new PreconditionRequiredError('If-Match is required')
      const ifMatch = parseIfMatch(rawIfMatch)
      if (ifMatch === null) throw new BadRequestError('invalid If-Match')

      const mime = url.searchParams.get('mime') ?? header(req, 'content-type')?.split(';')[0]
      const bytes = await readBody(req, config.maxUploadBytes)
      const updated = await store.putContent({
        tenantId: ctx.tenantId,
        userId: ctx.userId,
        documentId,
        bytes,
        ifMatch,
        mime,
      })
      sendJson(
        res,
        200,
        { document: updated.document, version: updated.version },
        { etag: versionEtag(updated.document.version) },
      )
      return
    }

    throw methodNotAllowed(['GET', 'HEAD', 'PUT'])
  }

  if (segments.length === 4 && segments[3] === 'versions') {
    if (req.method !== 'GET') throw methodNotAllowed(['GET'])
    sendJson(res, 200, { versions: await store.listVersions(ctx.tenantId, documentId) })
    return
  }

  throw new ApiError(404, 'not_found', 'route not found')
}

function methodNotAllowed(allow: string[]): ApiError {
  return Object.assign(new ApiError(405, 'method_not_allowed', 'method not allowed'), { allow })
}

export function createApiServer(deps: ApiDeps): Server {
  const auth = deps.auth ?? createAuthService(deps.config, deps.store)
  return createServer((req, res) => {
    const url = new URL(req.url ?? '/', 'http://localhost')
    if (applyCors(req, res, deps.config)) return
    void route(req, res, deps, url, auth).catch((err) => {
      if (err instanceof ApiError && 'allow' in err) {
        res.setHeader('Allow', (err as ApiError & { allow: string[] }).allow.join(', '))
      }
      sendError(res, err)
    })
  })
}
