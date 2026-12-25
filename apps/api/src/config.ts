import { resolve } from 'node:path'

export type DbDriver = 'memory' | 'sqlite' | 'postgres'
export type BlobDriver = 'memory' | 'local' | 's3'
export type AuthMode = 'dev' | 'proxy'

export interface ApiConfig {
  host: string
  port: number
  /** where the built web apps live (`<webRoot>/<app>/index.html`) */
  webRoot: string
  dataDir: string
  dbDriver: DbDriver
  sqlitePath: string
  databaseUrl: string | null
  blobDriver: BlobDriver
  blobDir: string
  s3: {
    bucket: string
    region: string
    endpoint: string | null
    prefix: string
  }
  authMode: AuthMode
  sessionSecret: string
  sessionTtlMs: number
  /** identity used by `dev` auth (and the seed) */
  devTenant: string
  devUser: string
  devDisplayName: string
  /** mounts every app when set; null keeps the API running headless */
  maxDocumentBytes: number
  /** a .docx seeded into `devTenant` on first start */
  seedDocx: string | null
  /** `proxy` auth: headers the reverse proxy sets after it authenticated the reader */
  proxyHeaders: { tenant: string; user: string; name: string }
}

const MB = 1024 * 1024

export function loadConfig(env: NodeJS.ProcessEnv = process.env, cwd = process.cwd()): ApiConfig {
  const dataDir = resolve(cwd, env.GENOFFICE_DATA_DIR ?? '.genoffice-data')
  const dbDriver = (env.DB_DRIVER as DbDriver | undefined) ?? 'sqlite'
  return {
    host: env.HOST ?? '0.0.0.0',
    port: Number(env.PORT ?? 8787),
    webRoot: resolve(cwd, env.GENOFFICE_WEB_ROOT ?? 'out/web'),
    dataDir,
    dbDriver,
    sqlitePath: resolve(cwd, env.SQLITE_PATH ?? `${dataDir}/genoffice.sqlite`),
    databaseUrl: env.DATABASE_URL ?? null,
    blobDriver: (env.BLOB_DRIVER as BlobDriver | undefined) ?? 'local',
    blobDir: resolve(cwd, env.BLOB_DIR ?? `${dataDir}/blobs`),
    s3: {
      bucket: env.S3_BUCKET ?? '',
      region: env.S3_REGION ?? 'us-east-1',
      endpoint: env.S3_ENDPOINT ?? null,
      prefix: env.S3_PREFIX ?? 'genoffice',
    },
    authMode: (env.AUTH_MODE as AuthMode | undefined) ?? 'dev',
    sessionSecret: env.SESSION_SECRET ?? 'genoffice-dev-session-secret',
    sessionTtlMs: Number(env.SESSION_TTL_MS ?? 7 * 24 * 60 * 60 * 1000),
    devTenant: env.GENOFFICE_TENANT ?? 'default',
    devUser: env.GENOFFICE_USER ?? 'local-user',
    devDisplayName: env.GENOFFICE_DISPLAY_NAME ?? '本地用户',
    maxDocumentBytes: Number(env.MAX_DOCUMENT_BYTES ?? 256 * MB),
    seedDocx: env.GENOFFICE_SEED_DOCX ? resolve(cwd, env.GENOFFICE_SEED_DOCX) : null,
    proxyHeaders: {
      tenant: env.GENOFFICE_PROXY_TENANT_HEADER ?? 'x-auth-request-tenant',
      user: env.GENOFFICE_PROXY_USER_HEADER ?? 'x-auth-request-user',
      name: env.GENOFFICE_PROXY_NAME_HEADER ?? 'x-auth-request-name',
    },
  }
}

export function assertConfig(config: ApiConfig): void {
  if (!Number.isInteger(config.port) || config.port <= 0 || config.port > 65535) {
    throw new Error(`PORT 不合法：${config.port}`)
  }
  if (config.dbDriver === 'postgres' && !config.databaseUrl) {
    throw new Error('DB_DRIVER=postgres 需要 DATABASE_URL')
  }
  if (config.blobDriver === 's3' && !config.s3.bucket) {
    throw new Error('BLOB_DRIVER=s3 需要 S3_BUCKET')
  }
  if (config.authMode === 'proxy' && config.sessionSecret === 'genoffice-dev-session-secret') {
    throw new Error('AUTH_MODE=proxy 必须设置 SESSION_SECRET')
  }
}
