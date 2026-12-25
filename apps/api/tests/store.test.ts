import { mkdtemp, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { LocalBlobStore } from '../src/local-blob-store.js'
import { SqliteDocumentStore } from '../src/store.js'

const DOCX = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
const bytes = (text: string) => new TextEncoder().encode(text)

let dir: string
let store: SqliteDocumentStore
let blobs: LocalBlobStore

beforeEach(async () => {
  dir = await mkdtemp(join(tmpdir(), 'genoffice-api-'))
  blobs = new LocalBlobStore(join(dir, 'blobs'))
  store = new SqliteDocumentStore(join(dir, 'docs.db'), blobs)
  await store.migrate()
})

afterEach(async () => {
  await store.close()
  await rm(dir, { recursive: true, force: true })
})

describe('SqliteDocumentStore', () => {
  it('round-trips a document through disk', async () => {
    const meta = await store.createDocument({
      tenantId: 't1',
      userId: 'alice',
      name: 'report.docx',
      mime: DOCX,
      bytes: bytes('hello sqlite'),
    })
    const ref = await store.getVersion('t1', meta.id)
    expect(new TextDecoder().decode(await blobs.read(ref.blobKey))).toBe('hello sqlite')
    expect(meta.version).toBe(1)
  })

  it('rejects a stale If-Match and reports the current version', async () => {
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

  it('isolates tenants', async () => {
    const meta = await store.createDocument({
      tenantId: 't1',
      userId: 'alice',
      name: 'a.docx',
      mime: DOCX,
      bytes: bytes('one'),
    })
    await expect(store.getDocument('t2', meta.id)).rejects.toMatchObject({ code: 'not_found' })
  })

  it('pages with a keyset cursor', async () => {
    for (let index = 0; index < 4; index += 1) {
      await store.createDocument({
        tenantId: 't1',
        userId: 'alice',
        name: `doc-${index}.docx`,
        mime: DOCX,
        bytes: bytes(`body-${index}`),
      })
    }
    const first = await store.listDocuments('t1', { limit: 3 })
    expect(first.documents).toHaveLength(3)
    const second = await store.listDocuments('t1', { limit: 3, cursor: first.nextCursor })
    expect(second.documents).toHaveLength(1)
    expect(second.nextCursor).toBeNull()
  })

  it('records memberships and audit entries', async () => {
    await store.ensurePrincipal('t1', 'alice', 'editor')
    await store.ensurePrincipal('t1', 'alice', 'owner')
    expect(await store.roleOf('t1', 'alice')).toBe('editor')

    await store.createDocument({
      tenantId: 't1',
      userId: 'alice',
      name: 'a.docx',
      mime: DOCX,
      bytes: bytes('one'),
    })
    const audit = await store.listAudit('t1')
    expect(audit).toHaveLength(1)
    expect(audit[0]?.action).toBe('document.create')
  })
})
