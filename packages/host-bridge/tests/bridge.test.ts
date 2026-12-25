import { describe, expect, it, vi } from 'vitest'
import type { DocumentMeta } from '@genoffice/host-contract'
import type { DocumentClient } from '../src/index'
import {
  createDocumentClient,
  createWebHost,
  DocumentConflictError,
  Transport,
  WebDocumentSession,
} from '../src/index'

function meta(version = 1, name = 'report.docx'): DocumentMeta {
  return {
    id: 'doc_1',
    appId: 'docs',
    name,
    mime: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    sizeBytes: 3,
    version,
    tenantId: 't',
    ownerId: 'u',
    createdAt: 1,
    updatedAt: 2,
  }
}

function json(body: unknown, init: ResponseInit = {}): Response {
  return new Response(JSON.stringify(body), {
    status: 200,
    headers: { 'content-type': 'application/json' },
    ...init,
  })
}

describe('Transport', () => {
  it('adds the CSRF header to unsafe methods only', async () => {
    const calls: Array<{ method: string; csrf: string | null }> = []
    const fetchImpl = vi.fn(async (_url: RequestInfo | URL, init?: RequestInit) => {
      const headers = new Headers(init?.headers)
      calls.push({ method: init?.method ?? 'GET', csrf: headers.get('x-genoffice-csrf') })
      return json({ ok: true })
    }) as unknown as typeof fetch
    const transport = new Transport({ fetchImpl, csrfToken: () => 'token-1' })
    await transport.json('/api/me')
    await transport.json('/api/documents', { method: 'POST', body: 'x' })
    expect(calls).toEqual([
      { method: 'GET', csrf: null },
      { method: 'POST', csrf: 'token-1' },
    ])
  })

  it('turns an error payload into a typed failure', async () => {
    const fetchImpl = vi.fn(async () =>
      json({ error: { code: 'bad-request', message: '名称不合法' } }, { status: 400 }),
    ) as unknown as typeof fetch
    const transport = new Transport({ fetchImpl })
    await expect(transport.json('/api/x')).rejects.toMatchObject({
      status: 400,
      code: 'bad-request',
      message: '名称不合法',
    })
  })
})

describe('document client', () => {
  it('sends If-Match on save and reports conflicts with the newer copy', async () => {
    const seen: Array<{ method: string; ifMatch: string | null }> = []
    const client = createDocumentClient({
      fetchImpl: (async (_url: RequestInfo | URL, init?: RequestInit) => {
        const headers = new Headers(init?.headers)
        seen.push({ method: init?.method ?? 'GET', ifMatch: headers.get('if-match') })
        return json({ error: { code: 'conflict', message: 'stale' } }, { status: 409 })
      }) as typeof fetch,
      csrfToken: () => 't',
    })
    await expect(client.update('doc_1', new Uint8Array([1]), 2)).rejects.toBeInstanceOf(
      DocumentConflictError,
    )
    expect(seen[0]).toEqual({ method: 'PUT', ifMatch: '"v2"' })
  })

  it('creates a document with its name and app in the query', async () => {
    let url = ''
    const client = createDocumentClient({
      fetchImpl: (async (input: RequestInfo | URL) => {
        url = String(input)
        return json(meta(1, '季度.docx'))
      }) as typeof fetch,
      csrfToken: () => 't',
    })
    const created = await client.create({
      name: '季度.docx',
      appId: 'docs',
      data: new Uint8Array([1, 2, 3]),
    })
    expect(created.name).toBe('季度.docx')
    expect(decodeURIComponent(url)).toContain('name=季度.docx')
    expect(url).toContain('app=docs')
  })
})

describe('document session', () => {
  it('keeps the version and virtual path in step after a save', async () => {
    const saved: Array<{ version: number }> = []
    const client = {
      update: async (_id: string, _data: unknown, version: number) => {
        saved.push({ version })
        return meta(version + 1)
      },
      rename: async (_id: string, name: string) => meta(2, name),
    } as unknown as DocumentClient
    const session = createSessionOf(client)
    expect(session.path).toBe('genoffice-doc://doc_1/report.docx')
    const after = await session.save(new Uint8Array([1]))
    expect(after.version).toBe(2)
    expect(session.version).toBe(2)
    expect(saved).toEqual([{ version: 1 }])
    await session.rename('新的名字.docx')
    expect(session.path).toBe('genoffice-doc://doc_1/新的名字.docx')
  })
})

function createSessionOf(client: DocumentClient) {
  return new WebDocumentSession(client, meta(1), new Uint8Array([1]))
}

describe('web host proxy', () => {
  it('answers missing native methods with safe defaults', async () => {
    const host = createWebHost<Record<string, unknown>>(
      { getTheme: async () => 'dark' },
      { values: { getRecentFiles: [] } },
    )
    expect(await (host.getTheme as () => Promise<string>)()).toBe('dark')
    expect(await (host.getRecentFiles as () => Promise<string[]>)()).toEqual([])
    expect(await (host.getPrinters as () => Promise<unknown>)()).toBeNull()
    expect((host.isDirty as () => boolean)()).toBe(false)
    expect((host.onSaveRequested as (h: () => void) => () => void)(() => {})()).toBeUndefined()
    expect(await (host.exportPdf as () => Promise<unknown>)()).toBeUndefined()
    expect(host.then).toBeUndefined()
  })
})
