import { resolve } from 'node:path'

export type DbDriver = 'sqlite' | 'postgres' | 'memory'
export type BlobDriver = 'local' | 's3' | 'memory'
export type AuthMode = 'dev' | 'oidc'

export interface OidcSettings {
  issuer: string
  audience: string
  clientId: string
  clientSecret: string
  redirectUri: string
  scopes: string
  authorizationEndpoint: string | null
  tokenEndpoint: string | null
  userinfoEndpoint: string | null
}

export interface AuthSettings {
  mode: AuthMode
  sessionSecret: string
  /** dev mode trusts these headers; the fallbacks keep local runs zero-config */
  devTenant: string
  devUser: string
  oidc: OidcSettings | null
}

export interface S3Settings {
  bucket: string
  region: string
  endpoint: string | null
  accessKeyId: string | null
  secretAccessKey: string | null
  forcePathStyle: boolean
}

export interface ApiConfig {
  host: string
  port: number
  publicBaseUrl: string
  db: { driver: DbDriver; sqliteFile: string; databaseUrl: string | null }
  blob: { driver: BlobDriver; localDir: string; s3: S3Settings | null }
  auth: AuthSettings
  limits: { maxDocumentBytes: number }
  /** when set, the server also serves the built docs web app from this directory */
  webRoot: string | null
  /** dev convenience: parse this .docx into the store when the tenant is empty */
  seedDocx: string | null
}

const DEFAULT_SESSION_SECRET = 'dev-only-insecure-session-secret'

class ConfigError extends Error {
  constructor(message: string) {
    super(message)
    this.name = 'ConfigError'
  }
}

export function loadConfig(env: NodeJS.ProcessEnv = process.env): ApiConfig {
  const dbDriver = oneOf('DB_DRIVER', env.DB_DRIVER, ['sqlite', 'postgres', 'memory'], 'memory')
  const blobDriver = oneOf('BLOB_DRIVER', env.BLOB_DRIVER, ['local', 's3', 'memory'], 'memory')
  const authMode = oneOf('AUTH_MODE', env.AUTH_MODE, ['dev', 'oidc'], 'dev')

  const databaseUrl = env.DATABASE_URL?.trim() || null
  if (dbDriver === 'postgres' && !databaseUrl) {
    throw new ConfigError('DB_DRIVER=postgres requires DATABASE_URL')
  }

  const s3 = readS3(env)
  if (blobDriver === 's3' && !s3) {
    throw new ConfigError('BLOB_DRIVER=s3 requires S3_BUCKET')
  }

  const auth = readAuth(env, authMode)

  return {
    host: env.HOST?.trim() || '0.0.0.0',
    port: readPort(env.PORT),
    publicBaseUrl: (env.PUBLIC_BASE_URL?.trim() || `http://localhost:${readPort(env.PORT)}`).replace(/\/+$/, ''),
    db: {
      driver: dbDriver,
      sqliteFile: resolve(env.GENOFFICE_DATA_DIR?.trim() || '.genoffice-data', 'docs.db'),
      databaseUrl,
    },
    blob: {
      driver: blobDriver,
      localDir: resolve(env.GENOFFICE_DATA_DIR?.trim() || '.genoffice-data', 'blobs'),
      s3,
    },
    auth,
    limits: {
      maxDocumentBytes: readPositiveInt(env.MAX_DOCUMENT_BYTES, 64 * 1024 * 1024),
    },
    webRoot: env.GENOFFICE_WEB_ROOT?.trim() ? resolve(env.GENOFFICE_WEB_ROOT.trim()) : null,
    seedDocx: env.GENOFFICE_SEED_DOCX?.trim() ? resolve(env.GENOFFICE_SEED_DOCX.trim()) : null,
  }
}

function readAuth(env: NodeJS.ProcessEnv, mode: AuthMode): AuthSettings {
  const sessionSecret = env.SESSION_SECRET?.trim() || DEFAULT_SESSION_SECRET
  const devTenant = env.GENOFFICE_DEV_TENANT?.trim() || 'demo'
  const devUser = env.GENOFFICE_DEV_USER?.trim() || 'demo@localhost'
  if (mode === 'dev') return { mode, sessionSecret, devTenant, devUser, oidc: null }

  const issuer = env.OIDC_ISSUER?.trim()
  const audience = env.OIDC_AUDIENCE?.trim()
  const clientId = env.OIDC_CLIENT_ID?.trim()
  const clientSecret = env.OIDC_CLIENT_SECRET?.trim()
  const redirectUri = env.OIDC_REDIRECT_URI?.trim()
  if (!issuer || !clientId || !clientSecret || !redirectUri) {
    throw new ConfigError(
      'AUTH_MODE=oidc requires OIDC_ISSUER, OIDC_CLIENT_ID, OIDC_CLIENT_SECRET and OIDC_REDIRECT_URI',
    )
  }
  if (sessionSecret === DEFAULT_SESSION_SECRET) {
    throw new ConfigError('AUTH_MODE=oidc requires a non-default SESSION_SECRET')
  }
  return {
    mode,
    sessionSecret,
    devTenant,
    devUser,
    oidc: {
      issuer,
      audience: audience ?? clientId,
      clientId,
      clientSecret,
      redirectUri,
      scopes: env.OIDC_SCOPES?.trim() || 'openid profile email',
      authorizationEndpoint: env.OIDC_AUTHORIZATION_ENDPOINT?.trim() || null,
      tokenEndpoint: env.OIDC_TOKEN_ENDPOINT?.trim() || null,
      userinfoEndpoint: env.OIDC_USERINFO_ENDPOINT?.trim() || null,
    },
  }
}

function readS3(env: NodeJS.ProcessEnv): S3Settings | null {
  const bucket = env.S3_BUCKET?.trim()
  if (!bucket) return null
  return {
    bucket,
    region: env.S3_REGION?.trim() || 'us-east-1',
    endpoint: env.S3_ENDPOINT?.trim() || null,
    accessKeyId: env.S3_ACCESS_KEY_ID?.trim() || null,
    secretAccessKey: env.S3_SECRET_ACCESS_KEY?.trim() || null,
    forcePathStyle: env.S3_FORCE_PATH_STYLE !== 'false',
  }
}

function oneOf<T extends string>(name: string, value: string | undefined, allowed: readonly T[], fallback: T): T {
  const raw = value?.trim()
  if (!raw) return fallback
  if (!allowed.includes(raw as T)) {
    throw new ConfigError(`${name} must be one of ${allowed.join(', ')}`)
  }
  return raw as T
}

function readPort(value: string | undefined): number {
  const parsed = Number(value ?? 8787)
  if (!Number.isInteger(parsed) || parsed <= 0 || parsed > 65535) {
    throw new ConfigError('PORT must be an integer between 1 and 65535')
  }
  return parsed
}

function readPositiveInt(value: string | undefined, fallback: number): number {
  const parsed = Number(value ?? fallback)
  return Number.isFinite(parsed) && parsed > 0 ? Math.floor(parsed) : fallback
}
