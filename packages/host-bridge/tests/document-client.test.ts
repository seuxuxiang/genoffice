import type { DocumentMeta } from '@genoffice/host-contract'
import { describe, expect, it } from 'vitest'
import { createDocumentClient, DocumentConflictError } from '../src/document-client'

const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'

const meta: DocumentMeta = {
  id: 'doc-1',
  tenantId: 't1',
  name: 'report.docx',
  mime: DOCX_MIME,
  version: 2,
  sizeBytes: 5,
  sha256: 'a'.repeat(64),
  createdBy: 'u1',
  createdAt: '2026-01-01T00:00:00.000Z',
  updatedAt: '2026-01-01T00:00:00.000Z',
}

function json(body: unknown, status = 200): Response {
  return new Response(JSON.stringify(body), {
    status,
    headers: { 'content-type': 'application/json' },
  })
}

describe('createDocumentClient', () => {
  it('creates a document with name and mime on the query string', async () => {
    const calls: Array<{ url: string; init?: RequestInit }> = []
    const fakeFetch = (async (url: string | URL | Request, init?: RequestInit) => {
      calls.push({ url: String(url), init })
      return json({ document: meta }, 201)
    }) as unknown as typeof fetch

    const client = createDocumentClient({ baseUrl: '/base', fetch: fakeFetch })
    const created = await client.create({ name: 'report.docx', mime: DOCX_MIME, bytes: 'hello' })

    expect(created.id).toBe('doc-1')
    expect(calls[0].url).toBe(
      `/base/api/documents?name=report.docx&mime=${encodeURIComponent(DOCX_MIME)}`,
    )
    expect(calls[0].init?.method).toBe('POST')
    expect(calls[0].init?.body).toBe('hello')
  })

  it('sends the read version as If-Match on update', async () => {
    const calls: Array<{ url: string; init?: RequestInit }> = []
    const fakeFetch = (async (url: string | URL | Request, init?: RequestInit) => {
      calls.push({ url: String(url), init })
      return json({ document: { ...meta, version: 3 } })
    }) as unknown as typeof fetch

    const client = createDocumentClient({ baseUrl: '', fetch: fakeFetch })
    const updated = await client.update({
      id: 'doc-1',
      bytes: 'v3',
      ifMatch: 2,
      mime: DOCX_MIME,
    })

    expect(updated.version).toBe(3)
    expect(calls[0].url).toBe(
      `/api/documents/doc-1/content?mime=${encodeURIComponent(DOCX_MIME)}`,
    )
    expect((calls[0].init?.headers as Record<string, string>)['if-match']).toBe('"v2"')
  })

  it('adds the CSRF header to mutating requests', async () => {
    const calls: Array<{ url: string; init?: RequestInit }> = []
    const fakeFetch = (async (url: string | URL | Request, init?: RequestInit) => {
      calls.push({ url: String(url), init })
      if (init?.method === 'DELETE') return new Response(null, { status: 204 })
      return json({ document: meta })
    }) as unknown as typeof fetch

    const client = createDocumentClient({ fetch: fakeFetch, csrf: () => 'tok-1' })
    await client.create({ name: 'a.docx', mime: DOCX_MIME, bytes: 'x' })
    await client.update({ id: 'doc-1', bytes: 'x', ifMatch: 1 })
    await client.remove('doc-1')

    for (const call of calls) {
      expect((call.init?.headers as Record<string, string>)['x-genoffice-csrf']).toBe('tok-1')
    }
  })

  it('maps a 409 into DocumentConflictError with the current version', async () => {
    const fakeFetch = (async () =>
      json(
        { error: { code: 'version_conflict', message: 'stale', currentVersion: 4 } },
        409,
      )) as unknown as typeof fetch

    const client = createDocumentClient({ fetch: fakeFetch })
    const error = await client
      .update({ id: 'doc-1', bytes: 'x', ifMatch: 2 })
      .catch((err: unknown) => err)
    expect(error).toBeInstanceOf(DocumentConflictError)
    expect((error as DocumentConflictError).currentVersion).toBe(4)
  })

  it('opens metadata and bytes together', async () => {
    const fakeFetch = (async (url: string | URL | Request) => {
      const value = String(url)
      if (value.endsWith('/content')) {
        return new Response(new Uint8Array([1, 2, 3]), {
          headers: { 'content-type': DOCX_MIME },
        })
      }
      return json({ document: meta })
    }) as unknown as typeof fetch

    const client = createDocumentClient({ fetch: fakeFetch })
    const opened = await client.open('doc-1')
    expect(opened.meta.name).toBe('report.docx')
    expect(Array.from(new Uint8Array(opened.bytes))).toEqual([1, 2, 3])
  })
})
