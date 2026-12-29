import { existsSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { createApiServer, loadConfig, type ApiConfig } from './server'

export * from './server'

export async function createRuntime(overrides: Partial<ApiConfig> = {}) {
  const config = { ...loadConfig(), ...overrides }
  const runtime = createApiServer({ config })
  await runtime.repo.init()
  if (config.seedDocx && existsSync(config.seedDocx)) {
    await runtime.documents.seed(runtime.auth.devSession(), config.seedDocx).catch((error: unknown) => {
      console.warn('[api] seed 失败:', error)
    })
  }
  return runtime
}

export async function startServer() {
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
    `[genoffice-api] http://${host === '0.0.0.0' ? 'localhost' : host}:${actual}` +
      ` (db=${runtime.config.dbDriver}, blobs=${runtime.config.blobDriver}, auth=${runtime.config.authMode})`,
  )
  return runtime
}

const entry = process.argv[1] ?? ''
if (entry !== '' && fileURLToPath(import.meta.url) === entry) {
  startServer().catch((error: unknown) => {
    console.error('[genoffice-api] 启动失败:', error)
    process.exitCode = 1
  })
}
