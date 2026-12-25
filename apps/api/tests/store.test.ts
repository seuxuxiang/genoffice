import { mkdtempSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { LocalBlobStore } from '../src/blob-store'
import { VersionConflictError } from '../src/errors'
import { DocumentStore } from '../src/store'

const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'

let dir: string
let blobs: LocalBlobStore
let store: DocumentStore

beforeEach(async () => {
  dir = mkdtempSync(join(tmpdir(), 'genoffice-store-'))
  blobs = new LocalBlobStore(join(dir, 'blobs'))
  store = new DocumentStore(join(dir, 'genoffice.sqlite'), blobs)
  await store.migrate()
  await store.ensurePrincipal('t1', 'u1')
})

afterEach(async () => {
  await store.close()
  rmSync(dir, { recursive: true, force: true })
})

describe('DocumentStore', () => {
  it('creates version 1 with content metadata and lists it', async () => {
    const created = await store.createDocument({
      tenantId: 't1',
      userId: 'u1',
      name: 'report.docx',
      mime: DOCX_MIME,
      bytes: Buffer.from('hello'),
    })

    expect(created.document.version).toBe(1)
    expect(created.document.sizeBytes).toBe(5)
    expect(created.document.sha256).toHaveLength(64)
    expect(created.document.name).toBe('report.docx')

    const page = await store.listDocuments('t1')
    expect(page.documents).toHaveLength(1)
    expect(page.documents[0]).toMatchObject({
      id: created.document.id,
      version: 1,
      sizeBytes: 5,
      sha256: created.document.sha256,
    })

    const stored = await blobs.read(`t/t1/d/${created.document.id}/v/1`)
    expect(stored.toString('utf8')).toBe('hello')
  })

  it('appends immutable versions and rejects a stale If-Match', async () => {
    const created = await store.createDocument({
      tenantId: 't1',
      userId: 'u1',
      name: 'report.docx',
      mime: DOCX_MIME,
      bytes: Buffer.from('v1'),
    })

    const updated = await store.putContent({
      tenantId: 't1',
      userId: 'u1',
      documentId: created.document.id,
      bytes: Buffer.from('v2'),
      ifMatch: 1,
    })
    expect(updated.document.version).toBe(2)
    expect(updated.document.sizeBytes).toBe(2)

    await expect(
      store.putContent({
        tenantId: 't1',
        userId: 'u1',
        documentId: created.document.id,
        bytes: Buffer.from('stale'),
        ifMatch: 1,
      }),
    ).rejects.toBeInstanceOf(VersionConflictError)

    expect((await store.listVersions('t1', created.document.id)).map((v) => v.version)).toEqual([2, 1])
  })

  it('never exposes another tenant document', async () => {
    await store.ensurePrincipal('t2', 'u2')
    const created = await store.createDocument({
      tenantId: 't1',
      userId: 'u1',
      name: 'private.docx',
      mime: DOCX_MIME,
      bytes: Buffer.from('secret'),
    })

    expect(await store.getDocument('t2', created.document.id)).toBeNull()
    await expect(
      store.putContent({
        tenantId: 't2',
        userId: 'u2',
        documentId: created.document.id,
        bytes: Buffer.from('hijack'),
        ifMatch: 1,
      }),
    ).rejects.toMatchObject({ status: 404 })
  })

  it('soft deletes and keeps an audit trail', async () => {
    const created = await store.createDocument({
      tenantId: 't1',
      userId: 'u1',
      name: 'gone.docx',
      mime: DOCX_MIME,
      bytes: Buffer.from('bye'),
    })
    await store.softDelete({ tenantId: 't1', userId: 'u1', documentId: created.document.id })

    expect(await store.getDocument('t1', created.document.id)).toBeNull()
    expect((await store.listDocuments('t1')).documents).toHaveLength(0)
    expect((await store.listAudit('t1')).map((entry) => entry.action)).toEqual([
      'document.delete',
      'document.create',
    ])
  })

  it('paginates with a keyset cursor', async () => {
    for (const name of ['a.docx', 'b.docx', 'c.docx']) {
      await store.createDocument({
        tenantId: 't1',
        userId: 'u1',
        name,
        mime: DOCX_MIME,
        bytes: Buffer.from(name),
      })
    }

    const first = await store.listDocuments('t1', { limit: 2 })
    expect(first.documents).toHaveLength(2)
    expect(first.nextCursor).not.toBeNull()

    const second = await store.listDocuments('t1', { limit: 2, cursor: first.nextCursor! })
    expect(second.documents).toHaveLength(1)
    expect(second.nextCursor).toBeNull()

    const ids = new Set([...first.documents, ...second.documents].map((doc) => doc.id))
    expect(ids.size).toBe(3)
  })
})
