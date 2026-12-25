import { readFile } from 'node:fs/promises'
import { basename } from 'node:path'
import { pathToFileURL } from 'node:url'
import { createAuthService } from './auth.js'
import type { BlobStore } from './blob-store.js'
import { loadConfig, type ApiConfig } from './config.js'
import { createApiServer } from './http/server.js'
import { MemoryBlobStore } from './memory-store.js'
import type { DocumentRepository } from './repository.js'
import { createS3BlobStore } from './s3-blob-store.js'

const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'

export interface Runtime {
  config: ApiConfig
  store: DocumentRepository
  blobs: BlobStore
}

/** Driver selection lives here so every entrypoint (CLI, tests, seed) agrees. */
export async function createRuntime(config: ApiConfig = loadConfig()): Promise<Runtime> {
  const blobs = await createBlobStore(config)
  const store = await createDocumentStore(config, blobs)
  await store.migrate()
  return { config, store, blobs }
}

async function createBlobStore(config: ApiConfig): Promise<BlobStore> {
  switch (config.blob.driver) {
    case 'memory':
      return new MemoryBlobStore()
    case 's3': {
      if (!config.blob.s3) throw new Error('BLOB_DRIVER=s3 requires S3_BUCKET')
      return createS3BlobStore(config.blob.s3)
    }
    case 'local': {
      const { LocalBlobStore } = await import('./local-blob-store.js')
      return new LocalBlobStore(config.blob.localDir)
    }
  }
}

async function createDocumentStore(config: ApiConfig, blobs: BlobStore): Promise<DocumentRepository> {
  switch (config.db.driver) {
    case 'memory': {
      const { MemoryDocumentStore } = await import('./memory-store.js')
      return new MemoryDocumentStore(blobs)
    }
    case 'postgres': {
      const { PostgresDocumentStore } = await import('./postgres-store.js')
      return PostgresDocumentStore.create(config.db.databaseUrl as string, blobs)
    }
    case 'sqlite': {
      // dynamic import: a Node runtime without node:sqlite must still boot the API
      const { SqliteDocumentStore } = await import('./store.js')
      const store = new SqliteDocumentStore(config.db.sqliteFile, blobs)
      await store.migrate()
      return store
    }
  }
}

/** First boot of a demo deployment has no documents; seed one so the UI has content. */
async function seed(config: ApiConfig, store: DocumentRepository): Promise<void> {
  if (!config.seedDocx || config.auth.mode !== 'dev') return
  const tenantId = config.auth.devTenant
  const userId = config.auth.devUser
  await store.ensurePrincipal(tenantId, userId, 'owner')
  const existing = await store.listDocuments(tenantId, { limit: 1 })
  if (existing.documents.length > 0) return
  const bytes = new Uint8Array(await readFile(config.seedDocx))
  await store.createDocument({
    tenantId,
    userId,
    name: basename(config.seedDocx),
    mime: DOCX_MIME,
    bytes,
  })
  console.log(`[api] seeded ${basename(config.seedDocx)} for tenant ${tenantId}`)
}

export async function start(): Promise<void> {
  const runtime = await createRuntime()
  const { config, store, blobs } = runtime
  await seed(config, store)
  const auth = createAuthService(config.auth)
  const handle = createApiServer({
    config,
    store,
    blobs,
    auth,
    logger: (message) => console.error(message),
  })

  handle.server.listen(config.port, config.host, () => {
    console.log(
      `[api] listening on http://${config.host}:${config.port} (db=${config.db.driver}, blob=${config.blob.driver}, auth=${config.auth.mode})`,
    )
    if (config.webRoot) console.log(`[api] serving web app from ${config.webRoot}`)
  })

  const shutdown = (signal: string) => {
    console.log(`[api] ${signal} received, shutting down`)
    void handle.close().then(() => store.close().finally(() => process.exit(0)))
  }
  process.on('SIGTERM', () => shutdown('SIGTERM'))
  process.on('SIGINT', () => shutdown('SIGINT'))
}

const invokedDirectly =
  process.argv[1] !== undefined && import.meta.url === pathToFileURL(process.argv[1]).href

if (invokedDirectly) {
  void start().catch((error: unknown) => {
    console.error('[api] failed to start:', error)
    process.exit(1)
  })
}
