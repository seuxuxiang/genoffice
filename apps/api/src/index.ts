import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { Pool } from 'pg'
import { loadConfig } from './config.js'
import { LocalBlobStore, type BlobStore } from './blob-store.js'
import { createS3Client, S3BlobStore } from './s3-blob-store.js'
import { SqliteDocumentStore } from './store.js'
import { PostgresDocumentStore } from './postgres-store.js'
import { createAuthService } from './auth.js'
import type { DocumentRepository } from './repository.js'
import { createApiServer } from './http/server.js'

const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'

const config = loadConfig()

const blobs: BlobStore =
  config.blobDriver === 's3'
    ? new S3BlobStore(createS3Client(config.s3), config.s3.bucket)
    : new LocalBlobStore(join(config.dataDir, 'blobs'))

const store: DocumentRepository =
  config.dbDriver === 'postgres'
    ? new PostgresDocumentStore(new Pool({ connectionString: config.databaseUrl }), blobs)
    : new SqliteDocumentStore(join(config.dataDir, 'genoffice.sqlite'), blobs)

await store.migrate()
if (config.auth.mode === 'dev') {
  await store.ensurePrincipal(config.devTenantId, config.devUserId, 'owner')
}

// Dev convenience for the web slice: seed one document so the editor has
// something to open. Never enabled unless the environment asks for it.
const seedPath = process.env.GENOFFICE_SEED_DOCX
if (
  seedPath &&
  config.auth.mode === 'dev' &&
  (await store.listDocuments(config.devTenantId, { limit: 1 })).documents.length === 0
) {
  const seeded = await store.createDocument({
    tenantId: config.devTenantId,
    userId: config.devUserId,
    name: seedPath.split(/[\\/]/).pop() ?? 'welcome.docx',
    mime: DOCX_MIME,
    bytes: readFileSync(seedPath),
  })
  console.log(`[api] seeded document ${seeded.document.id}`)
  console.log(`[api] open http://127.0.0.1:5180/web.html?doc=${seeded.document.id}`)
}

const auth = createAuthService(config, store)
const server = createApiServer({ config, store, blobs, auth })
server.listen(config.port, config.host, () => {
  console.log(
    `[api] listening on http://${config.host}:${config.port} (db=${config.dbDriver}, blob=${config.blobDriver}, auth=${config.auth.mode})`,
  )
})

let closing = false
function shutdown(): void {
  if (closing) return
  closing = true
  server.close(() => {
    void store.close().finally(() => process.exit(0))
  })
  server.closeAllConnections?.()
}

process.on('SIGINT', shutdown)
process.on('SIGTERM', shutdown)
