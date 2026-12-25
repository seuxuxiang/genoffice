import { createHash } from 'node:crypto'
import {
  GetObjectCommand,
  HeadObjectCommand,
  PutObjectCommand,
  S3Client,
} from '@aws-sdk/client-s3'
import type { BlobStore } from './blob-store.js'
import { NotFoundError } from './errors.js'

export interface S3BlobConfig {
  endpoint?: string
  region: string
  bucket: string
  accessKeyId?: string
  secretAccessKey?: string
  forcePathStyle: boolean
}

export function createS3Client(config: S3BlobConfig): S3Client {
  return new S3Client({
    region: config.region,
    endpoint: config.endpoint,
    forcePathStyle: config.forcePathStyle,
    credentials:
      config.accessKeyId && config.secretAccessKey
        ? { accessKeyId: config.accessKeyId, secretAccessKey: config.secretAccessKey }
        : undefined,
  })
}

function assertBucketKey(key: string): void {
  const parts = key.split('/')
  if (
    parts.length === 0 ||
    parts.some((part) => part === '.' || part === '..' || !/^[A-Za-z0-9._-]+$/.test(part))
  ) {
    throw new Error(`invalid blob key: ${key}`)
  }
}

function isNotFound(err: unknown): boolean {
  if (!err || typeof err !== 'object') return false
  const value = err as { name?: string; $metadata?: { httpStatusCode?: number } }
  return (
    value.name === 'NoSuchKey' ||
    value.name === 'NotFound' ||
    value.$metadata?.httpStatusCode === 404
  )
}

/**
 * S3 / MinIO adapter. Keys are the same tenant-scoped keys the local store uses
 * (`t/<tenant>/d/<document>/v/<version>`), so switching drivers does not move
 * document ids or versions.
 */
export class S3BlobStore implements BlobStore {
  constructor(
    private readonly client: S3Client,
    private readonly bucket: string,
  ) {}

  async write(key: string, bytes: Uint8Array): Promise<{ sha256: string; sizeBytes: number }> {
    assertBucketKey(key)
    await this.client.send(
      new PutObjectCommand({
        Bucket: this.bucket,
        Key: key,
        Body: bytes,
        ContentLength: bytes.byteLength,
      }),
    )
    return {
      sha256: createHash('sha256').update(bytes).digest('hex'),
      sizeBytes: bytes.byteLength,
    }
  }

  async read(key: string): Promise<Buffer> {
    return this.readRange(key)
  }

  async readRange(key: string, start = 0, end?: number): Promise<Buffer> {
    assertBucketKey(key)
    const range = end === undefined ? `bytes=${start}-` : `bytes=${start}-${end}`
    try {
      const response = await this.client.send(
        new GetObjectCommand({
          Bucket: this.bucket,
          Key: key,
          Range: range,
        }),
      )
      const body = response.Body as { transformToByteArray(): Promise<Uint8Array> } | undefined
      if (!body) throw new NotFoundError('blob missing')
      return Buffer.from(await body.transformToByteArray())
    } catch (err) {
      if (isNotFound(err)) throw new NotFoundError('blob missing')
      throw err
    }
  }

  async size(key: string): Promise<number> {
    assertBucketKey(key)
    try {
      const response = await this.client.send(
        new HeadObjectCommand({ Bucket: this.bucket, Key: key }),
      )
      return Number(response.ContentLength ?? 0)
    } catch (err) {
      if (isNotFound(err)) throw new NotFoundError('blob missing')
      throw err
    }
  }
}
