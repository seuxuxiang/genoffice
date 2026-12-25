/**
 * Process configuration.
 *
 * Dev defaults run entirely on this machine: SQLite metadata, local blob files
 * and trusted `x-genoffice-tenant` / `x-genoffice-user` headers. The SaaS profile
 * sets `DB_DRIVER=postgres`, `BLOB_DRIVER=s3` and `AUTH_MODE=oidc`.
 *
 * `AUTH_MODE=oidc` also requires `OIDC_ISSUER`, `OIDC_AUDIENCE` and a real
 * `SESSION_SECRET`. The browser login flow (BFF authorization code + PKCE) turns
 * on when `OIDC_CLIENT_ID` is set; add `OIDC_CLIENT_SECRET` for confidential
 * clients, `OIDC_REDIRECT_URI` when the callback cannot be derived from the
 * request, and `PUBLIC_BASE_URL` when the API runs behind a proxy.
 */
export type DbDriver = 'sqlite' | 'postgres'
export type BlobDriver = 'local' | 's3'
export type AuthMode = 'dev' | 'oidc'

export interface S3Settings {
  endpoint?: string
  region: string
  bucket: string
  accessKeyId?: string
  secretAccessKey?: string
  forcePathStyle: boolean
}

export interface AuthSettings {
  mode: AuthMode
  issuer?: string
  audience?: string
  jwksUri?: string
  tenantClaim: string
  rolesClaim: string
  sessionSecret: string
  sessionTtlSeconds: number
  secureCookies: boolean
  /** BFF login flow: authorization-code + PKCE, exchanged on this server */
  clientId?: string
  clientSecret?: string
  redirectUri?: string
  scopes: string[]
  authorizationEndpoint?: string
  tokenEndpoint?: string
}

export interface ApiConfig {
  host: string
  port: number
  dataDir: string
  /** absolute public origin, used to build OIDC redirect URIs behind a proxy */
  publicBaseUrl?: string
  corsOrigins: string[]
  maxUploadBytes: number
  dbDriver: DbDriver
  databaseUrl?: string
  blobDriver: BlobDriver
  s3: S3Settings
  auth: AuthSettings
  /** derived from `auth.mode`; kept for the dev seed and compatibility */
  devAuth: boolean
  devTenantId: string
  devUserId: string
}

function positiveInt(value: string | undefined, fallback: number): number {
  const parsed = Number(value)
  return Number.isSafeInteger(parsed) && parsed > 0 ? parsed : fallback
}

function bool(value: string | undefined, fallback: boolean): boolean {
  if (value === undefined) return fallback
  return value === '1' || value.toLowerCase() === 'true'
}

export function loadConfig(env: NodeJS.ProcessEnv = process.env): ApiConfig {
  const dbDriver: DbDriver = env.DB_DRIVER === 'postgres' ? 'postgres' : 'sqlite'
  const databaseUrl = env.DATABASE_URL
  const blobDriver: BlobDriver = env.BLOB_DRIVER === 's3' ? 's3' : 'local'
  const authMode: AuthMode =
    env.AUTH_MODE === 'oidc' || (!env.AUTH_MODE && env.OIDC_ISSUER) ? 'oidc' : 'dev'
  const sessionSecret = env.SESSION_SECRET ?? 'dev-only-session-secret-change-me'

  const config: ApiConfig = {
    host: env.HOST ?? '127.0.0.1',
    port: positiveInt(env.PORT, 8787),
    dataDir: env.GENOFFICE_DATA_DIR ?? '.genoffice-data',
    publicBaseUrl: env.PUBLIC_BASE_URL?.replace(/\/+$/, ''),
    corsOrigins: (
      env.CORS_ORIGINS ?? 'http://localhost:5180,http://127.0.0.1:5180,http://localhost:5173'
    )
      .split(',')
      .map((origin) => origin.trim())
      .filter(Boolean),
    maxUploadBytes: positiveInt(env.MAX_UPLOAD_BYTES, 128 * 1024 * 1024),
    dbDriver,
    databaseUrl,
    blobDriver,
    s3: {
      endpoint: env.S3_ENDPOINT,
      region: env.S3_REGION ?? 'us-east-1',
      bucket: env.S3_BUCKET ?? '',
      accessKeyId: env.S3_ACCESS_KEY_ID,
      secretAccessKey: env.S3_SECRET_ACCESS_KEY,
      forcePathStyle: bool(env.S3_FORCE_PATH_STYLE, true),
    },
    auth: {
      mode: authMode,
      issuer: env.OIDC_ISSUER,
      audience: env.OIDC_AUDIENCE,
      jwksUri: env.OIDC_JWKS_URI,
      tenantClaim: env.OIDC_TENANT_CLAIM ?? 'tenant_id',
      rolesClaim: env.OIDC_ROLES_CLAIM ?? 'roles',
      sessionSecret,
      sessionTtlSeconds: positiveInt(env.SESSION_TTL_SECONDS, 8 * 60 * 60),
      secureCookies: bool(env.SECURE_COOKIES, env.NODE_ENV === 'production'),
      clientId: env.OIDC_CLIENT_ID,
      clientSecret: env.OIDC_CLIENT_SECRET,
      redirectUri: env.OIDC_REDIRECT_URI,
      scopes: (env.OIDC_SCOPES ?? 'openid profile email')
        .split(/[\s,]+/)
        .filter(Boolean),
      authorizationEndpoint: env.OIDC_AUTHORIZATION_ENDPOINT,
      tokenEndpoint: env.OIDC_TOKEN_ENDPOINT,
    },
    devAuth: authMode === 'dev',
    devTenantId: env.GENOFFICE_DEV_TENANT ?? 'dev-tenant',
    devUserId: env.GENOFFICE_DEV_USER ?? 'dev-user',
  }

  if (config.dbDriver === 'postgres' && !config.databaseUrl) {
    throw new Error('DATABASE_URL is required when DB_DRIVER=postgres')
  }
  if (config.blobDriver === 's3' && !config.s3.bucket) {
    throw new Error('S3_BUCKET is required when BLOB_DRIVER=s3')
  }
  if (config.auth.mode === 'oidc') {
    if (!config.auth.issuer || !config.auth.audience) {
      throw new Error('OIDC_ISSUER and OIDC_AUDIENCE are required when AUTH_MODE=oidc')
    }
    if (config.auth.sessionSecret === 'dev-only-session-secret-change-me') {
      throw new Error('SESSION_SECRET must be set when AUTH_MODE=oidc')
    }
  }

  return config
}
