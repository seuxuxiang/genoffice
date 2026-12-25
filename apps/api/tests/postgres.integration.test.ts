import { randomUUID } from 'node:crypto'
import { mkdtempSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { Pool } from 'pg'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { LocalBlobStore } from '../src/blob-store'
import {
  BadRequestError,
  NotFoundError,
  PreconditionRequiredError,
  VersionConflictError,
} from '../src/errors'
import { PostgresDocumentStore } from '../src/postgres-store'

/**
 * Opt-in integration test. Point `TEST_DATABASE_URL` at a disposable database
 * (the suite creates and then removes its own tenant rows):
 *
 *   TEST_DATABASE_URL=postgres://user:pass@host:5432/genoffice_test npm test -w @genoffice/api
 */
const databaseUrl = process.env.TEST_DATABASE_URL
const suite = databaseUrl ? describe : describe.skip

suite('PostgresDocumentStore', () => {
  const tenantId = `it-${randomUUID()}`
  const otherTenant = `it-${randomUUID()}`
  const pageTenant = `it-${randomUUID()}`
  const userId = `tester-${randomUUID()}`
  const otherUser = `tester-${randomUUID()}`
  const tenants = [tenantId, otherTenant, pageTenant]

  let dir: string
  let pool: Pool
  let store: PostgresDocumentStore

  beforeAll(async () => {
    dir = mkdtempSync(join(tmpdir(), 'genoffice-pg-'))
    pool = new Pool({ connectionString: databaseUrl })
    store = new PostgresDocumentStore(pool, new LocalBlobStore(join(dir, 'blobs')))
    await store.migrate()
    await store.ensurePrincipal(tenantId, userId, 'owner')
    await store.ensurePrincipal(otherTenant, otherUser, 'owner')
    await store.ensurePrincipal(pageTenant, userId, 'owner')
  })

  afterAll(async () => {
    if (!pool) return
    await pool.query('DELETE FROM audit_logs WHERE tenant_id = ANY($1)', [tenants])
    await pool.query('DELETE FROM tenants WHERE id = ANY($1)', [tenants])
    await pool.query('DELETE FROM users WHERE id = ANY($1)', [[userId, otherUser]])
    await store.close()
    rmSync(dir, { recursive: true, force: true })
  })

  it('round-trips a document through create, update and delete', async () => {
    const created = await store.createDocument({
      tenantId,
      userId,
      name: 'report.docx',
      mime: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      bytes: Buffer.from('v1 body'),
    })
    expect(created.document.version).toBe(1)
    expect(created.document.sizeBytes).toBe(7)

    const fetched = await store.getDocument(tenantId, created.document.id)
    expect(fetched).toMatchObject({ name: 'report.docx', version: 1, tenantId })

    const updated = await store.putContent({
      tenantId,
      userId,
      documentId: created.document.id,
      ifMatch: 1,
      bytes: Buffer.from('v2 body'),
    })
    expect(updated.document.version).toBe(2)

    await expect(
      store.putContent({
        tenantId,
        userId,
        documentId: created.document.id,
        ifMatch: 1,
        bytes: Buffer.from('stale'),
      }),
    ).rejects.toBeInstanceOf(VersionConflictError)

    const versions = await store.listVersions(tenantId, created.document.id)
    expect(versions.map((version) => version.version)).toEqual([2, 1])

    const content = await store.getVersion(tenantId, created.document.id, 1)
    const bytes = await new LocalBlobStore(join(dir, 'blobs')).read(content.blobKey)
    expect(bytes.toString()).toBe('v1 body')

    await store.softDelete({ tenantId, userId, documentId: created.document.id })
    expect(await store.getDocument(tenantId, created.document.id)).toBeNull()
    await expect(store.getVersion(tenantId, created.document.id)).rejects.toBeInstanceOf(
      NotFoundError,
    )
  })

  it('requires a positive If-Match and non-empty content', async () => {
    const created = await store.createDocument({
      tenantId,
      userId,
      name: 'guards.docx',
      mime: 'application/octet-stream',
      bytes: Buffer.from('body'),
    })
    await expect(
      store.putContent({
        tenantId,
        userId,
        documentId: created.document.id,
        ifMatch: 0,
        bytes: Buffer.from('x'),
      }),
    ).rejects.toBeInstanceOf(PreconditionRequiredError)
    await expect(
      store.putContent({
        tenantId,
        userId,
        documentId: created.document.id,
        ifMatch: 1,
        bytes: Buffer.alloc(0),
      }),
    ).rejects.toBeInstanceOf(BadRequestError)
  })

  it('isolates tenants and paginates listings by keyset', async () => {
    const ids: string[] = []
    for (const name of ['a.docx', 'b.docx', 'c.docx']) {
      const created = await store.createDocument({
        tenantId: pageTenant,
        userId,
        name,
        mime: 'application/octet-stream',
        bytes: Buffer.from(name),
      })
      ids.push(created.document.id)
    }

    const first = await store.listDocuments(pageTenant, { limit: 2 })
    expect(first.documents).toHaveLength(2)
    expect(first.nextCursor).toBeTruthy()

    const second = await store.listDocuments(pageTenant, { limit: 2, cursor: first.nextCursor! })
    expect(second.documents).toHaveLength(1)
    expect(second.nextCursor).toBeNull()

    const seen = new Set(
      [...first.documents, ...second.documents].map((document) => document.id),
    )
    for (const id of ids) expect(seen.has(id)).toBe(true)

    const foreign = await store.listDocuments(otherTenant)
    expect(foreign.documents).toHaveLength(0)
    await expect(store.getDocument(otherTenant, ids[0])).resolves.toBeNull()
  })

  it('records an audit trail for mutations', async () => {
    const created = await store.createDocument({
      tenantId,
      userId,
      name: 'audited.docx',
      mime: 'application/octet-stream',
      bytes: Buffer.from('body'),
    })
    await store.renameDocument({
      tenantId,
      userId,
      documentId: created.document.id,
      name: 'renamed.docx',
    })
    const audit = await store.listAudit(tenantId, 50)
    const actions = audit.map((entry) => entry.action)
    expect(actions).toContain('document.create')
    expect(actions).toContain('document.rename')
  })
})
