import { mkdtempSync, rmSync } from 'node:fs'
import type { Server } from 'node:http'
import type { AddressInfo } from 'node:net'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { LocalBlobStore } from '../src/blob-store'
import { loadConfig } from '../src/config'
import { DocumentStore } from '../src/store'
import { createApiServer } from '../src/http/server'

const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'

let dir: string
let store: DocumentStore
let server: Server
let baseUrl: string

beforeEach(async () => {
  dir = mkdtempSync(join(tmpdir(), 'genoffice-api-'))
  const config = loadConfig({
    GENOFFICE_DATA_DIR: dir,
    GENOFFICE_DEV_TENANT: 't1',
    GENOFFICE_DEV_USER: 'u1',
    MAX_UPLOAD_BYTES: '1048576',
  })
  const blobs = new LocalBlobStore(join(dir, 'blobs'))
  store = new DocumentStore(join(dir, 'genoffice.sqlite'), blobs)
  await store.migrate()
  await store.ensurePrincipal('t1', 'u1')

  server = createApiServer({ config, store, blobs })
  await new Promise<void>((resolve) => server.listen(0, '127.0.0.1', resolve))
  const address = server.address() as AddressInfo
  baseUrl = `http://127.0.0.1:${address.port}`
})

afterEach(async () => {
  server.closeAllConnections?.()
  await new Promise<void>((resolve) => server.close(() => resolve()))
  await store.close()
  rmSync(dir, { recursive: true, force: true })
})

function headers(tenant = 't1', user = 'u1'): Record<string, string> {
  return {
    'x-genoffice-tenant': tenant,
    'x-genoffice-user': user,
  }
}

async function createDocument(body = 'hello'): Promise<{
  id: string
  etag: string
}> {
  const response = await fetch(
    `${baseUrl}/api/documents?name=hello.docx&mime=${encodeURIComponent(DOCX_MIME)}`,
    { method: 'POST', headers: headers(), body },
  )
  expect(response.status).toBe(201)
  const json = (await response.json()) as { document: { id: string } }
  return { id: json.document.id, etag: response.headers.get('etag') ?? '' }
}

describe('document HTTP API', () => {
  it('creates a document and serves its bytes', async () => {
    const { id, etag } = await createDocument()
    expect(etag).toBe('"v1"')

    const meta = await fetch(`${baseUrl}/api/documents/${id}`, { headers: headers() })
    expect(meta.status).toBe(200)
    expect(meta.headers.get('etag')).toBe('"v1"')

    const content = await fetch(`${baseUrl}/api/documents/${id}/content`, { headers: headers() })
    expect(content.status).toBe(200)
    expect(content.headers.get('accept-ranges')).toBe('bytes')
    expect(await content.text()).toBe('hello')
  })

  it('appends a version and rejects a stale If-Match', async () => {
    const { id, etag } = await createDocument('hello')

    const updated = await fetch(`${baseUrl}/api/documents/${id}/content`, {
      method: 'PUT',
      headers: { ...headers(), 'if-match': etag, 'content-type': DOCX_MIME },
      body: 'hello v2',
    })
    expect(updated.status).toBe(200)
    expect(updated.headers.get('etag')).toBe('"v2"')

    const stale = await fetch(`${baseUrl}/api/documents/${id}/content`, {
      method: 'PUT',
      headers: { ...headers(), 'if-match': etag, 'content-type': DOCX_MIME },
      body: 'stale',
    })
    expect(stale.status).toBe(409)
    expect(stale.headers.get('etag')).toBe('"v2"')
    expect(await stale.json()).toMatchObject({
      error: { code: 'version_conflict', currentVersion: 2 },
    })

    const content = await fetch(`${baseUrl}/api/documents/${id}/content`, { headers: headers() })
    expect(await content.text()).toBe('hello v2')
  })

  it('requires If-Match for writes', async () => {
    const { id } = await createDocument()
    const response = await fetch(`${baseUrl}/api/documents/${id}/content`, {
      method: 'PUT',
      headers: { ...headers(), 'content-type': DOCX_MIME },
      body: 'no precondition',
    })
    expect(response.status).toBe(428)
  })

  it('supports single range reads and conditional GET', async () => {
    const { id } = await createDocument('hello world')

    const range = await fetch(`${baseUrl}/api/documents/${id}/content`, {
      headers: { ...headers(), Range: 'bytes=6-10' },
    })
    expect(range.status).toBe(206)
    expect(range.headers.get('content-range')).toBe('bytes 6-10/11')
    expect(await range.text()).toBe('world')

    const notModified = await fetch(`${baseUrl}/api/documents/${id}/content`, {
      headers: { ...headers(), 'if-none-match': '"v1"' },
    })
    expect(notModified.status).toBe(304)
  })

  it('never serves another tenant document', async () => {
    const { id } = await createDocument()
    const response = await fetch(`${baseUrl}/api/documents/${id}`, {
      headers: headers('t2', 'u2'),
    })
    expect(response.status).toBe(404)
  })

  it('answers preflight with CORS headers', async () => {
    const response = await fetch(`${baseUrl}/api/documents`, {
      method: 'OPTIONS',
      headers: {
        origin: 'http://localhost:5173',
        'access-control-request-method': 'POST',
      },
    })
    expect(response.status).toBe(204)
    expect(response.headers.get('access-control-allow-origin')).toBe('http://localhost:5173')
    expect(response.headers.get('access-control-allow-methods')).toContain('PUT')
  })

  it('dispatches the compatibility RPC channels', async () => {
    const response = await fetch(`${baseUrl}/api/rpc`, {
      method: 'POST',
      headers: { ...headers(), 'content-type': 'application/json' },
      body: JSON.stringify({ c: 'app:get-language', a: [] }),
    })
    expect(response.status).toBe(200)
    expect(await response.json()).toEqual({ ok: true, result: 'zh' })

    const unknown = await fetch(`${baseUrl}/api/rpc`, {
      method: 'POST',
      headers: { ...headers(), 'content-type': 'application/json' },
      body: JSON.stringify({ c: 'nope:nope', a: [] }),
    })
    expect(await unknown.json()).toMatchObject({
      ok: false,
      error: { code: 'unknown_channel' },
    })
  })
})
