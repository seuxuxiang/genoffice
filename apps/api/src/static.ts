import { createReadStream } from 'node:fs'
import { stat } from 'node:fs/promises'
import type { IncomingMessage, ServerResponse } from 'node:http'
import { extname, join, normalize, resolve } from 'node:path'
import { HOST_APPS } from '@genoffice/host-contract'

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
  '.avif': 'image/avif',
  '.ico': 'image/x-icon',
  '.woff': 'font/woff',
  '.woff2': 'font/woff2',
  '.ttf': 'font/ttf',
  '.otf': 'font/otf',
  '.wasm': 'application/wasm',
  '.map': 'application/json; charset=utf-8',
  '.txt': 'text/plain; charset=utf-8',
  '.pdf': 'application/pdf',
  '.mp4': 'video/mp4',
  '.webm': 'video/webm',
  '.mp3': 'audio/mpeg',
  '.wav': 'audio/wav',
}

export function mimeOf(path: string): string {
  return MIME[extname(path).toLowerCase()] ?? 'application/octet-stream'
}

/**
 * Serves the built web apps from one root:
 *   `/`            portal
 *   `/docs/...`    out/web/docs
 *   `/sheets/...`  out/web/sheets
 * Unknown extension-less paths fall back to the nearest index.html so client
 * side routing keeps working.
 */
export class StaticHost {
  private readonly root: string

  constructor(webRoot: string) {
    this.root = resolve(webRoot)
  }

  async handle(req: IncomingMessage, res: ServerResponse, url: URL): Promise<boolean> {
    if (req.method !== 'GET' && req.method !== 'HEAD') return false
    const pathname = decodeURIComponent(url.pathname)
    if (pathname.startsWith('/api/')) return false

    const segments = pathname.split('/').filter(Boolean)
    const first = segments[0] ?? ''
    const app = HOST_APPS.find((candidate) => candidate.id === first)
    if (app && segments.length === 1 && !pathname.endsWith('/')) {
      res.writeHead(308, { location: `${url.pathname}/${url.search}` })
      res.end()
      return true
    }

    const rootDir = app ? join(this.root, app.id) : join(this.root, 'portal')
    const relative = app ? segments.slice(1) : segments
    const found = await this.resolveFile(rootDir, relative, Boolean(app))
    if (!found) return false
    await this.sendFile(req, res, found.path, found.immutable)
    return true
  }

  private async resolveFile(
    rootDir: string,
    segments: string[],
    isApp: boolean,
  ): Promise<{ path: string; immutable: boolean } | null> {
    const root = resolve(rootDir)
    const target = resolve(join(root, ...segments))
    if (target !== root && !target.startsWith(root + '/')) return null
    const direct = await stat(target).catch(() => null)
    if (direct?.isFile()) {
      return { path: target, immutable: isHashedAsset(segments) }
    }
    if (direct?.isDirectory()) {
      const index = join(target, 'index.html')
      const indexStat = await stat(index).catch(() => null)
      if (indexStat?.isFile()) return { path: index, immutable: false }
    }
    // client-side route: hand it the app shell
    const index = join(root, 'index.html')
    const indexStat = await stat(index).catch(() => null)
    if (indexStat?.isFile() && (isApp || segments.length === 0 || !extname(target))) {
      return { path: index, immutable: false }
    }
    return null
  }

  private async sendFile(
    req: IncomingMessage,
    res: ServerResponse,
    path: string,
    immutable: boolean,
  ): Promise<void> {
    const info = await stat(path)
    res.writeHead(200, {
      'content-type': mimeOf(path),
      'content-length': String(info.size),
      'cache-control': immutable ? 'public, max-age=31536000, immutable' : 'no-cache',
      'x-content-type-options': 'nosniff',
    })
    if (req.method === 'HEAD') {
      res.end()
      return
    }
    createReadStream(path).pipe(res)
  }
}

function isHashedAsset(segments: string[]): boolean {
  const name = segments[segments.length - 1] ?? ''
  return /[-.][0-9a-f]{8,}\.[a-z0-9]+$/i.test(name)
}
