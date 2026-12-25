import type { Server } from 'node:http'
import { existsSync } from 'node:fs'
import { SessionAuth } from './auth'
import { createBlobStore, type BlobStore } from './blob-store'
import { assertConfig, loadConfig, type ApiConfig } from './config'
import { DocumentService } from './document-service'
import { createApiServer } from './http/server'
import { MemoryRepository } from './memory-store'
import { PostgresRepository } from './postgres-store'
import type { Repository } from './repository'
import { SqliteRepository } from './sqlite-store'
import { StaticHost } from './static'

export interface Runtime {
  config: ApiConfig
  repo: Repository
  blobs: BlobStore
  documents: DocumentService
  auth: SessionAuth
  server: Server
  close(): Promise<void>
}

export function createRepository(config: ApiConfig): Repository {
  switch (config.dbDriver) {
    case 'postgres':
      return new PostgresRepository(config.databaseUrl ?? '')
    case 'memory':
      return new MemoryRepository()
    case 'sqlite':
    default:
      return new SqliteRepository(config.sqlitePath)
  }
}

export async function createRuntime(overrides: Partial<ApiConfig> = {}): Promise<Runtime> {
  const config = { ...loadConfig(), ...overrides }
  assertConfig(config)
  const repo = createRepository(config)
  await repo.init()
  const blobs = createBlobStore(config)
  const documents = new DocumentService(repo, blobs, config)
  const auth = new SessionAuth(config)
  const server = createApiServer({
    config,
    documents,
    auth,
    staticHost: new StaticHost(config.webRoot),
  })

  if (config.seedDocx && existsSync(config.seedDocx)) {
    await documents
      .seedDocx(auth.devSession(), config.seedDocx)
      .catch((error: unknown) => console.warn('[api] seed 失败:', error))
  }

  let closed = false
  return {
    config,
    repo,
    blobs,
    documents,
    auth,
    server,
    async close() {
      if (closed) return
      closed = true
      await new Promise<void>((resolve) => server.close(() => resolve()))
      await repo.close()
    },
  }
}

export async function startServer(): Promise<Runtime> {
  const runtime = await createRuntime()
  const { host, port } = runtime.config
  await new Promise<void>((resolve, reject) => {
    runtime.server.once('error', reject)
    runtime.server.listen(port, host, () => {
      runtime.server.off('error', reject)
      resolve()
    })
  })
  const address = runtime.server.address()
  const actual = typeof address === 'object' && address ? address.port : port
  console.log(
    `[genoffice-api] listening on http://${host === '0.0.0.0' ? 'localhost' : host}:${actual}` +
      ` (db=${runtime.config.dbDriver}, blobs=${runtime.config.blobDriver}, auth=${runtime.config.authMode})`,
  )
  return runtime
}

const entry = process.argv[1] ?? ''
if (entry === new URL(import.meta.url).pathname || entry.endsWith('/apps/api/dist/index.js')) {
  startServer().catch((error: unknown) => {
    console.error('[genoffice-api] 启动失败:', error)
    process.exitCode = 1
  })
}
