import { notFound } from './errors.js'
import { assertSegment, type BlobStore } from './blob-store.js'

interface S3Command {
  readonly __s3Command: true
}

interface S3ClientLike {
  send(command: unknown): Promise<Record<string, unknown>>
}

interface S3Sdk {
  S3Client: new (options: Record<string, unknown>) => S3ClientLike
  PutObjectCommand: new (input: Record<string, unknown>) => S3Command
  GetObjectCommand: new (input: Record<string, unknown>) => S3Command
  HeadObjectCommand: new (input: Record<string, unknown>) => S3Command
}

export interface S3BlobOptions {
  bucket: string
  region?: string | null
  endpoint?: string | null
  accessKeyId?: string | null
  secretAccessKey?: string | null
  forcePathStyle?: boolean
}

/** `@aws-sdk/client-s3` is optional: only BLOB_DRIVER=s3 deployments install it. */
async function loadSdk(): Promise<S3Sdk> {
  const specifier = '@aws-sdk/client-s3'
  return (await import(specifier)) as unknown as S3Sdk
}

export async function createS3BlobStore(options: S3BlobOptions): Promise<BlobStore> {
  const sdk = await loadSdk()
  const client = new sdk.S3Client({
    region: options.region ?? 'us-east-1',
    ...(options.endpoint ? { endpoint: options.endpoint, forcePathStyle: options.forcePathStyle ?? true } : {}),
    ...(options.accessKeyId && options.secretAccessKey
      ? { credentials: { accessKeyId: options.accessKeyId, secretAccessKey: options.secretAccessKey } }
      : {}),
  })
  return new S3BlobStore(client, options.bucket, sdk)
}

export class S3BlobStore implements BlobStore {
  constructor(
    private readonly client: S3ClientLike,
    private readonly bucket: string,
    private readonly sdk: Pick<S3Sdk, 'PutObjectCommand' | 'GetObjectCommand' | 'HeadObjectCommand'>,
  ) {}

  private key(key: string): string {
    return key.split('/').map(assertSegment).join('/')
  }

  async write(key: string, bytes: Uint8Array): Promise<void> {
    await this.client.send(
      new this.sdk.PutObjectCommand({
        Bucket: this.bucket,
        Key: this.key(key),
        Body: bytes,
        ContentLength: bytes.byteLength,
        ContentType: 'application/octet-stream',
      }),
    )
  }

  async read(key: string): Promise<Uint8Array> {
    return this.readRange(key, 0, Number.POSITIVE_INFINITY)
  }

  async readRange(key: string, start: number, end: number): Promise<Uint8Array> {
    const range = Number.isFinite(end) ? `bytes=${start}-${Math.max(start, end - 1)}` : `bytes=${start}-`
    const response = await this.send({ Key: this.key(key), Range: range })
    const body = response.Body as { transformToByteArray?: () => Promise<Uint8Array> } | undefined
    if (!body?.transformToByteArray) throw notFound('document content is missing')
    return body.transformToByteArray()
  }

  async size(key: string): Promise<number> {
    const response = await this.head(key)
    return Number(response.ContentLength ?? 0)
  }

  private async send(input: Record<string, unknown>): Promise<Record<string, unknown>> {
    try {
      return await this.client.send(
        new this.sdk.GetObjectCommand({ Bucket: this.bucket, ...input }),
      )
    } catch (error) {
      throw s3Missing(error)
    }
  }

  private async head(key: string): Promise<Record<string, unknown>> {
    try {
      return await this.client.send(new this.sdk.HeadObjectCommand({ Bucket: this.bucket, Key: this.key(key) }))
    } catch (error) {
      throw s3Missing(error)
    }
  }
}

function s3Missing(error: unknown): unknown {
  const status = (error as { $metadata?: { httpStatusCode?: number } } | null)?.$metadata?.httpStatusCode
  const name = (error as { name?: string } | null)?.name
  return status === 404 || name === 'NoSuchKey' || name === 'NotFound'
    ? notFound('document content is missing')
    : error
}
