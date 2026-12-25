import { mkdtemp, mkdir, rm, writeFile } from 'node:fs/promises'
import type { AddressInfo } from 'node:net'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { DevAuthService } from '../src/auth.js'
import { loadConfig, type ApiConfig } from '../src/config.js'
import { createApiServer, type ApiServerHandle } from '../src/http/server.js'
import { MemoryBlobStore, MemoryDocumentStore } from '../src/memory-store.js'

const DOCX = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
const bytes = (text: string) => new TextEncoder().encode(text)

let dir: string
let handle: ApiServerHandle
let base: string
let config: ApiConfig
let store: MemoryDocumentStore

beforeEach(async () => {
  dir = await mkdtemp(join(tmpdir(), 'genoffice-http-'))
  await mkdir(join(dir, 'assets'), { recursive: true })
  await writeFile(join(dir, 'web.html'), '<!doctype html><title>docs</title>')
  await writeFile(join(dir, 'assets', 'app.js'), 'console.log("hi")')

  config = loadConfig({
    PORT: '8787',
    DB_DRIVER: 'memory',
    BLOB_DRIVER: 'memory',
    AUTH_MODE: 'dev',
    GENOFFICE_DEV_TENANT: 'demo',
    GENOFFICE_DEV_USER: 'demo@localhost',
    GENOFFICE_WEB_ROOT: dir,
  })
  const blobs = new MemoryBlobStore()
  store = new MemoryDocumentStore(blobs)
  await store.migrate()
  handle = createApiServer({ config, store, blobs, auth: new DevAuthService(config.auth) })
  await new Promise<void>((resolve) => handle.server.listen(0, '127.0.0.1', resolve))
  const address = handle.server.address() as AddressInfo
  base = `http://127.0.0.1:${address.port}`
})

afterEach(async () => {
  await handle.close()
  await rm(dir, { recursive: true, force: true })
})

async function createDocument(name = 'report.docx', body = 'hello world'): Promise<string> {
  const response = await fetch(`${base}/api/documents?name=${encodeURIComponent(name)}&mime=${DOCX}`, {
    method: 'POST',
    headers: { 'content-type': DOCX },
    body: bytes(body),
  })
  expect(response.status).toBe(201)
  const payload = (await response.json()) as { document: { id: string } }
  return payload.document.id
}

describe('GET /healthz', () => {
  it('reports the auth mode without a session', async () => {
    const response = await fetch(`${base}/healthz`)
    expect(response.status).toBe(200)
    await expect(response.json()).resolves.toMatchObject({ ok: true, auth: 'dev' })
  })
})

describe('documents resource', () => {
  it('creates, lists and reads a document', async () => {
    const id = await createDocument()
    const list = await fetch(`${base}/api/documents`)
    expect(list.status).toBe(200)
    const page = (await list.json()) as { documents: Array<{ id: string; version: number }> }
    expect(page.documents.map((doc) => doc.id)).toEqual([id])
    expect(page.documents[0]?.version).toBe(1)

    const one = await fetch(`${base}/api/documents/${id}`)
    await expect(one.json()).resolves.toMatchObject({ document: { id, name: 'report.docx' } })

    const content = await fetch(`${base}/api/documents/${id}/content`)
    expect(content.status).toBe(200)
    expect(content.headers.get('etag')).toBe('"v1"')
    expect(await content.text()).toBe('hello world')
  })

  it('answers 304 for a matching If-None-Match and 206 for a range', async () => {
    const id = await createDocument('range.docx', '0123456789')
    const cached = await fetch(`${base}/api/documents/${id}/content`, {
      headers: { 'if-none-match': '"v1"' },
    })
    expect(cached.status).toBe(304)

    const partial = await fetch(`${base}/api/documents/${id}/content`, {
      headers: { range: 'bytes=2-5' },
    })
    expect(partial.status).toBe(206)
    expect(partial.headers.get('content-range')).toBe('bytes 2-5/10')
    expect(await partial.text()).toBe('2345')
  })

  it('requires If-Match and reports the current version on conflict', async () => {
    const id = await createDocument()
    const missing = await fetch(`${base}/api/documents/${id}/content`, {
      method: 'PUT',
      body: bytes('next'),
    })
    expect(missing.status).toBe(428)
    await expect(missing.json()).resolves.toMatchObject({ error: { code: 'precondition_required' } })

    const saved = await fetch(`${base}/api/documents/${id}/content`, {
      method: 'PUT',
      headers: { 'if-match': '"v1"', 'content-type': DOCX },
      body: bytes('version two'),
    })
    expect(saved.status).toBe(200)
    expect(saved.headers.get('etag')).toBe('"v2"')
    await expect(saved.json()).resolves.toMatchObject({ document: { version: 2, sizeBytes: 11 } })

    const conflict = await fetch(`${base}/api/documents/${id}/content`, {
      method: 'PUT',
      headers: { 'if-match': '"v1"' },
      body: bytes('stale'),
    })
    expect(conflict.status).toBe(409)
    await expect(conflict.json()).resolves.toMatchObject({
      error: { code: 'version_conflict', currentVersion: 2 },
    })

    const versions = await fetch(`${base}/api/documents/${id}/versions`)
    const payload = (await versions.json()) as { versions: Array<{ version: number }> }
    expect(payload.versions.map((entry) => entry.version)).toEqual([2, 1])
  })

  it('renames and soft deletes', async () => {
    const id = await createDocument()
    const renamed = await fetch(`${base}/api/documents/${id}`, {
      method: 'PATCH',
      headers: { 'content-type': 'application/json' },
      body: JSON.stringify({ name: 'renamed.docx' }),
    })
    await expect(renamed.json()).resolves.toMatchObject({ document: { name: 'renamed.docx' } })

    const removed = await fetch(`${base}/api/documents/${id}`, { method: 'DELETE' })
    expect(removed.status).toBe(204)
    const gone = await fetch(`${base}/api/documents/${id}`)
    expect(gone.status).toBe(404)
  })

  it('keeps tenants apart through the dev tenant header', async () => {
    const id = await createDocument()
    const other = await fetch(`${base}/api/documents/${id}`, {
      headers: { 'x-genoffice-tenant': 'other-tenant' },
    })
    expect(other.status).toBe(404)
  })

  it('rejects an oversized body with 413', async () => {
    const small = loadConfig({
      PORT: '8787',
      MAX_DOCUMENT_BYTES: '8',
      DB_DRIVER: 'memory',
      BLOB_DRIVER: 'memory',
    })
    const tight = createApiServer({
      config: small,
      store,
      blobs: new MemoryBlobStore(),
      auth: new DevAuthService(small.auth),
    })
    await new Promise<void>((resolve) => tight.server.listen(0, '127.0.0.1', resolve))
    const address = tight.server.address() as AddressInfo
    const response = await fetch(`http://127.0.0.1:${address.port}/api/documents?name=a.docx`, {
      method: 'POST',
      body: bytes('this body is definitely too large'),
    })
    expect(response.status).toBe(413)
    await tight.close()
  })
})

describe('rpc compatibility', () => {
  it('answers known channels and names unknown ones', async () => {
    const known = await fetch(`${base}/api/rpc`, {
      method: 'POST',
      headers: { 'content-type': 'application/json' },
      body: JSON.stringify({ c: 'app:get-language', a: [] }),
    })
    await expect(known.json()).resolves.toEqual({ ok: true, result: 'zh' })

    const unknown = await fetch(`${base}/api/rpc`, {
      method: 'POST',
      headers: { 'content-type': 'application/json' },
      body: JSON.stringify({ c: 'docs:nope', a: [] }),
    })
    await expect(unknown.json()).resolves.toMatchObject({
      ok: false,
      error: { code: 'unknown_channel' },
    })
  })
})

describe('static web app', () => {
  it('serves the SPA shell at / with no-store', async () => {
    const response = await fetch(`${base}/`)
    expect(response.status).toBe(200)
    expect(response.headers.get('content-type')).toContain('text/html')
    expect(response.headers.get('cache-control')).toBe('no-store')
    expect(await response.text()).toContain('docs')
  })

  it('serves hashed assets as immutable and refuses traversal', async () => {
    const asset = await fetch(`${base}/assets/app.js`)
    expect(asset.status).toBe(200)
    expect(asset.headers.get('cache-control')).toContain('immutable')

    const escape = await fetch(`${base}/../package.json`)
    expect([400, 404]).toContain(escape.status)
  })
})

describe('session exchange', () => {
  it('returns the demo principal for a dev token', async () => {
    const response = await fetch(`${base}/api/auth/session`, {
      method: 'POST',
      headers: { 'content-type': 'application/json' },
      body: JSON.stringify({ token: 'someone@example.com' }),
    })
    expect(response.status).toBe(200)
    await expect(response.json()).resolves.toMatchObject({
      context: { tenantId: 'demo', userId: 'someone@example.com' },
    })
  })
})
