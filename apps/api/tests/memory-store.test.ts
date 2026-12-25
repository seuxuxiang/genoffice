import { describe, expect, it } from 'vitest'
import { ApiError } from '../src/errors.js'
import { MemoryBlobStore, MemoryDocumentStore } from '../src/memory-store.js'

const DOCX = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
const bytes = (text: string) => new TextEncoder().encode(text)

function makeStore(): { store: MemoryDocumentStore; blobs: MemoryBlobStore } {
  const blobs = new MemoryBlobStore()
  return { store: new MemoryDocumentStore(blobs), blobs }
}

describe('MemoryDocumentStore', () => {
  it('creates version 1 and keeps the blob addressable', async () => {
    const { store, blobs } = makeStore()
    const meta = await store.createDocument({
      tenantId: 't1',
      userId: 'alice',
      name: 'report.docx',
      mime: DOCX,
      bytes: bytes('hello'),
    })
    expect(meta.version).toBe(1)
    expect(meta.sizeBytes).toBe(5)
    expect(meta.sha256).toHaveLength(64)

    const ref = await store.getVersion('t1', meta.id)
    expect(ref.meta.version).toBe(1)
    expect(new TextDecoder().decode(await blobs.read(ref.blobKey))).toBe('hello')
  })

  it('bumps the version only when If-Match still matches', async () => {
    const { store } = makeStore()
    const meta = await store.createDocument({
      tenantId: 't1',
      userId: 'alice',
      name: 'a.docx',
      mime: DOCX,
      bytes: bytes('one'),
    })
    const updated = await store.putContent({
      tenantId: 't1',
      userId: 'alice',
      documentId: meta.id,
      ifMatch: 1,
      bytes: bytes('two'),
    })
    expect(updated.version).toBe(2)

    await expect(
      store.putContent({
        tenantId: 't1',
        userId: 'alice',
        documentId: meta.id,
        ifMatch: 1,
        bytes: bytes('stale'),
      }),
    ).rejects.toMatchObject({ code: 'version_conflict', currentVersion: 2 })

    const versions = await store.listVersions('t1', meta.id)
    expect(versions.map((entry) => entry.version)).toEqual([2, 1])
  })

  it('hides documents from other tenants', async () => {
    const { store } = makeStore()
    const meta = await store.createDocument({
      tenantId: 't1',
      userId: 'alice',
      name: 'a.docx',
      mime: DOCX,
      bytes: bytes('one'),
    })
    await expect(store.getDocument('t2', meta.id)).rejects.toBeInstanceOf(ApiError)
    const page = await store.listDocuments('t2')
    expect(page.documents).toHaveLength(0)
  })

  it('paginates with an opaque cursor', async () => {
    const { store } = makeStore()
    for (let index = 0; index < 5; index += 1) {
      await store.createDocument({
        tenantId: 't1',
        userId: 'alice',
        name: `doc-${index}.docx`,
        mime: DOCX,
        bytes: bytes(`body-${index}`),
      })
      await new Promise((resolve) => setTimeout(resolve, 2))
    }
    const first = await store.listDocuments('t1', { limit: 2 })
    expect(first.documents).toHaveLength(2)
    expect(first.nextCursor).toBeTruthy()

    const seen = new Set(first.documents.map((doc) => doc.id))
    let cursor = first.nextCursor
    let pages = 1
    while (cursor) {
      const next = await store.listDocuments('t1', { limit: 2, cursor })
      pages += 1
      for (const doc of next.documents) {
        expect(seen.has(doc.id)).toBe(false)
        seen.add(doc.id)
      }
      cursor = next.nextCursor
    }
    expect(pages).toBe(3)
    expect(seen.size).toBe(5)
  })

  it('soft deletes and audits mutations', async () => {
    const { store } = makeStore()
    const meta = await store.createDocument({
      tenantId: 't1',
      userId: 'alice',
      name: 'a.docx',
      mime: DOCX,
      bytes: bytes('one'),
    })
    await store.softDelete({ tenantId: 't1', userId: 'alice', documentId: meta.id })
    await expect(store.getDocument('t1', meta.id)).rejects.toMatchObject({ code: 'not_found' })
    expect((await store.listDocuments('t1')).documents).toHaveLength(0)

    const audit = await store.listAudit('t1')
    expect(audit.map((entry) => entry.action)).toEqual(['document.delete', 'document.create'])
  })

  it('normalizes names and mime types', async () => {
    const { store } = makeStore()
    const meta = await store.createDocument({
      tenantId: 't1',
      userId: 'alice',
      name: '../../etc/passwd',
      mime: 'not a mime',
      bytes: bytes('one'),
    })
    expect(meta.name).toBe('passwd')
    expect(meta.mime).toBe('application/octet-stream')
  })
})
