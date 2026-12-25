import { readFile, stat } from 'node:fs/promises'
import { extname, join, normalize, sep } from 'node:path'
import type { ServerResponse } from 'node:http'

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
  '.txt': 'text/plain; charset=utf-8',
  '.docx': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
}

/**
 * The API and the built web app share one origin, so the FunctionWeb runtime is
 * a single process: `/api/*` is the service, everything else is the SPA.
 */
export async function serveStatic(
  webRoot: string,
  pathname: string,
  method: string,
  res: ServerResponse,
): Promise<boolean> {
  if (method !== 'GET' && method !== 'HEAD') return false

  let decoded: string
  try {
    decoded = decodeURIComponent(pathname)
  } catch {
    return false
  }
  if (decoded.includes('\u0000')) return false

  const relative = decoded === '/' ? '/web.html' : decoded
  const target = normalize(join(webRoot, relative))
  if (target !== webRoot && !target.startsWith(`${webRoot}${sep}`)) return false

  let body: Uint8Array
  try {
    const info = await stat(target)
    if (!info.isFile()) return false
    body = new Uint8Array(await readFile(target))
  } catch {
    return false
  }

  const extension = extname(target).toLowerCase()
  const immutable = relative.startsWith('/assets/')
  res.statusCode = 200
  res.setHeader('content-type', MIME[extension] ?? 'application/octet-stream')
  res.setHeader('content-length', String(body.byteLength))
  res.setHeader(
    'cache-control',
    immutable ? 'public, max-age=31536000, immutable' : extension === '.html' ? 'no-store' : 'no-cache',
  )
  if (method === 'HEAD') {
    res.end()
  } else {
    res.end(Buffer.from(body))
  }
  return true
}
