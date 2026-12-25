import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import type { AddressInfo } from 'node:net'
import type { DocumentMeta, DocumentListPage, HostSession } from '@genoffice/host-contract'
import { createRuntime, type Runtime } from '../src/index'

interface Client {
  base: string
  cookie: string
  csrf: string
  session: HostSession
  fetch(path: string, init?: RequestInit): Promise<Response>
}

async function boot(
  overrides: Record<string, unknown> = {},
  initialHeaders: Record<string, string> = {},
): Promise<{ runtime: Runtime; client: Client }> {
  const runtime = await createRuntime({
    dbDriver: 'memory',
    blobDriver: 'memory',
    authMode: 'dev',
    seedDocx: null,
    ...overrides,
  })
  await new Promise<void>((resolve) => runtime.server.listen(0, '127.0.0.1', resolve))
  const { port } = runtime.server.address() as AddressInfo
  const base = `http://127.0.0.1:${port}`

  const first = await fetch(`${base}/api/me`, { headers: initialHeaders })
  expect(first.status).toBe(200)
  const session = (await first.json()) as HostSession
  const setCookies = first.headers.getSetCookie()
  const cookie = setCookies.map((entry) => entry.split(';')[0]).join('; ')
  const csrf = /genoffice_csrf=([^;]+)/.exec(cookie)?.[1] ?? ''
  return {
    runtime,
    client: {
      base,
      cookie,
      csrf,
      session,
      async fetch(path, init = {}) {
        const headers = new Headers(init.headers)
        if (init.method && init.method !== 'GET' && init.method !== 'HEAD') {
          headers.set('x-genoffice-csrf', csrf)
        }
        headers.set('cookie', cookie)
        return fetch(`${base}${path}`, { ...init, headers })
      },
    },
  }
}

let runtime: Runtime | null = null
let client: Client

beforeEach(async () => {
  const booted = await boot()
  runtime = booted.runtime
  client = booted.client
})

afterEach(async () => {
  await runtime?.close()
  runtime = null
})

async function createDoc(name = '报告.docx', body = 'hello-docx'): Promise<DocumentMeta> {
  const response = await client.fetch(`/api/documents?name=${encodeURIComponent(name)}&app=docs`, {
    method: 'POST',
    body,
    headers: { 'content-type': 'application/octet-stream' },
  })
  expect(response.status).toBe(201)
  return (await response.json()) as DocumentMeta
}

describe('sessions', () => {
  it('issues a dev session on first contact', () => {
    expect(client.session.userId).toBe('local-user')
    expect(client.session.tenantId).toBe('default')
    expect(client.csrf).not.toBe('')
  })

  it('rejects an unsafe request without the CSRF header', async () => {
    const response = await fetch(`${client.base}/api/documents?name=a.docx&app=docs`, {
      method: 'POST',
      body: 'x',
      headers: { cookie: client.cookie, 'content-type': 'application/octet-stream' },
    })
    expect(response.status).toBe(403)
    expect(((await response.json()) as { error: { code: string } }).error.code).toBe('csrf')
  })
})

describe('documents', () => {
  it('creates, lists and reads a document', async () => {
    const created = await createDoc()
    expect(created.version).toBe(1)
    expect(created.appId).toBe('docs')
    expect(created.name).toBe('报告.docx')

    const listed = (await (await client.fetch('/api/documents?app=docs')).json()) as DocumentListPage
    expect(listed.items.map((item) => item.id)).toEqual([created.id])

    const content = await client.fetch(`/api/documents/${created.id}/content`)
    expect(await content.text()).toBe('hello-docx')
    expect(content.headers.get('etag')).toBe('"v1"')
    expect(content.headers.get('content-type')).toContain('wordprocessingml')
    expect(content.headers.get('x-genoffice-name')).toBe(encodeURIComponent('报告.docx'))
  })

  it('saves with If-Match and bumps the version', async () => {
    const created = await createDoc()
    const saved = await client.fetch(`/api/documents/${created.id}/content`, {
      method: 'PUT',
      body: 'second',
      headers: { 'content-type': 'application/octet-stream', 'if-match': '"v1"' },
    })
    expect(saved.status).toBe(200)
    const meta = (await saved.json()) as DocumentMeta
    expect(meta.version).toBe(2)
    expect(await (await client.fetch(`/api/documents/${created.id}/content`)).text()).toBe('second')

    const stale = await client.fetch(`/api/documents/${created.id}/content`, {
      method: 'PUT',
      body: 'third',
      headers: { 'if-match': '"v1"' },
    })
    expect(stale.status).toBe(409)
    const versions = (await (
      await client.fetch(`/api/documents/${created.id}/versions`)
    ).json()) as Array<{ version: number }>
    expect(versions.map((entry) => entry.version)).toEqual([2, 1])
    const first = await client.fetch(`/api/documents/${created.id}/versions/1/content`)
    expect(await first.text()).toBe('hello-docx')
  })

  it('renames and deletes', async () => {
    const created = await createDoc()
    const renamed = await client.fetch(`/api/documents/${created.id}`, {
      method: 'PATCH',
      body: JSON.stringify({ name: '季度总结.docx' }),
      headers: { 'content-type': 'application/json' },
    })
    expect(((await renamed.json()) as DocumentMeta).name).toBe('季度总结.docx')

    const rejected = await client.fetch(`/api/documents/${created.id}`, {
      method: 'PATCH',
      body: JSON.stringify({ name: 'no-extension' }),
      headers: { 'content-type': 'application/json' },
    })
    expect(rejected.status).toBe(400)

    expect((await client.fetch(`/api/documents/${created.id}`, { method: 'DELETE' })).status).toBe(
      204,
    )
    expect((await client.fetch(`/api/documents/${created.id}`)).status).toBe(404)
  })

  it('refuses an unknown extension and an oversized body', async () => {
    const bad = await client.fetch('/api/documents?name=evil.exe&app=docs', {
      method: 'POST',
      body: 'x',
    })
    expect(bad.status).toBe(400)

    const small = await boot({ maxDocumentBytes: 4 })
    try {
      const response = await small.client.fetch('/api/documents?name=a.docx&app=docs', {
        method: 'POST',
        body: 'too-big',
      })
      expect(response.status).toBe(413)
    } finally {
      await small.runtime.close()
    }
  })

  it('serves a byte range', async () => {
    const created = await createDoc('range.docx', '0123456789')
    const partial = await client.fetch(`/api/documents/${created.id}/content`, {
      headers: { range: 'bytes=2-5' },
    })
    expect(partial.status).toBe(206)
    expect(await partial.text()).toBe('2345')
    expect(partial.headers.get('content-range')).toBe('bytes 2-5/10')
  })

  it('keeps tenants apart', async () => {
    await createDoc()
    const other = await boot({ devTenant: 'other' })
    try {
      const listed = (await (await other.client.fetch('/api/documents')).json()) as DocumentListPage
      expect(listed.items).toHaveLength(0)
    } finally {
      await other.runtime.close()
    }
  })
})

describe('proxy auth', () => {
  it('requires the identity headers', async () => {
    const proxy = await boot({ authMode: 'proxy', sessionSecret: 'a-long-test-secret' }, {
      'x-auth-request-user': 'alice',
      'x-auth-request-tenant': 'acme',
    })
    try {
      const anonymous = await fetch(`${proxy.client.base}/api/me`)
      expect(anonymous.status).toBe(401)

      const identified = await fetch(`${proxy.client.base}/api/me`, {
        headers: { 'x-auth-request-user': 'alice', 'x-auth-request-tenant': 'acme' },
      })
      expect(identified.status).toBe(200)
      const session = (await identified.json()) as HostSession
      expect(session.userId).toBe('alice')
      expect(session.tenantId).toBe('acme')
      expect(session.mode).toBe('proxy')
    } finally {
      await proxy.runtime.close()
    }
  })
})

describe('health', () => {
  it('reports the drivers in use', async () => {
    const response = await fetch(`${client.base}/healthz`)
    const body = (await response.json()) as { ok: boolean; db: string; apps: string[] }
    expect(body.ok).toBe(true)
    expect(body.db).toBe('memory')
    expect(body.apps).toContain('whiteboard')
  })
})
