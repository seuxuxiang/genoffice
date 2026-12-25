import { mkdir, readFile, rm, writeFile } from 'node:fs/promises'
import { dirname, join, normalize, resolve } from 'node:path'
import type { ApiConfig } from './config'

export interface BlobStore {
  put(key: string, bytes: Uint8Array): Promise<void>
  get(key: string): Promise<Uint8Array | null>
  delete(key: string): Promise<void>
}

/** Bytes in memory: tests and ephemeral demos. */
export class MemoryBlobStore implements BlobStore {
  private readonly blobs = new Map<string, Uint8Array>()

  async put(key: string, bytes: Uint8Array): Promise<void> {
    this.blobs.set(key, bytes)
  }

  async get(key: string): Promise<Uint8Array | null> {
    return this.blobs.get(key) ?? null
  }

  async delete(key: string): Promise<void> {
    this.blobs.delete(key)
  }
}

/** Bytes on the local filesystem, one file per version. */
export class LocalBlobStore implements BlobStore {
  private readonly root: string

  constructor(root: string) {
    this.root = resolve(root)
  }

  private pathOf(key: string): string {
    const path = resolve(join(this.root, normalize(key)))
    if (path !== this.root && !path.startsWith(this.root + '/')) {
      throw new Error(`非法的 blob key：${key}`)
    }
    return path
  }

  async put(key: string, bytes: Uint8Array): Promise<void> {
    const path = this.pathOf(key)
    await mkdir(dirname(path), { recursive: true })
    await writeFile(path, bytes)
  }

  async get(key: string): Promise<Uint8Array | null> {
    try {
      return new Uint8Array(await readFile(this.pathOf(key)))
    } catch (error) {
      if ((error as NodeJS.ErrnoException).code === 'ENOENT') return null
      throw error
    }
  }

  async delete(key: string): Promise<void> {
    await rm(this.pathOf(key), { force: true })
  }
}

/** Bytes in an S3-compatible bucket; the SDK is imported only when configured. */
export class S3BlobStore implements BlobStore {
  private client: unknown = null

  constructor(private readonly config: ApiConfig['s3']) {}

  private async sdk(): Promise<typeof import('@aws-sdk/client-s3')> {
    return import('@aws-sdk/client-s3')
  }

  private async c(): Promise<import('@aws-sdk/client-s3').S3Client> {
    if (!this.client) {
      const { S3Client } = await this.sdk()
      this.client = new S3Client({
        region: this.config.region,
        ...(this.config.endpoint ? { endpoint: this.config.endpoint, forcePathStyle: true } : {}),
      })
    }
    return this.client as import('@aws-sdk/client-s3').S3Client
  }

  private objectKey(key: string): string {
    return this.config.prefix === '' ? key : `${this.config.prefix}/${key}`
  }

  async put(key: string, bytes: Uint8Array): Promise<void> {
    const { PutObjectCommand } = await this.sdk()
    await (await this.c()).send(
      new PutObjectCommand({
        Bucket: this.config.bucket,
        Key: this.objectKey(key),
        Body: bytes,
      }),
    )
  }

  async get(key: string): Promise<Uint8Array | null> {
    const { GetObjectCommand } = await this.sdk()
    try {
      const result = (await (await this.c()).send(
        new GetObjectCommand({ Bucket: this.config.bucket, Key: this.objectKey(key) }),
      )) as { Body?: { transformToByteArray(): Promise<Uint8Array> } }
      if (!result.Body) return null
      return new Uint8Array(await result.Body.transformToByteArray())
    } catch (error) {
      if ((error as { name?: string }).name === 'NoSuchKey') return null
      throw error
    }
  }

  async delete(key: string): Promise<void> {
    const { DeleteObjectCommand } = await this.sdk()
    await (await this.c()).send(
      new DeleteObjectCommand({ Bucket: this.config.bucket, Key: this.objectKey(key) }),
    )
  }
}

export function createBlobStore(config: ApiConfig): BlobStore {
  switch (config.blobDriver) {
    case 'memory':
      return new MemoryBlobStore()
    case 's3':
      return new S3BlobStore(config.s3)
    case 'local':
    default:
      return new LocalBlobStore(config.blobDir)
  }
}
