import { createHash, randomUUID } from 'node:crypto'
import { mkdir, open, readFile, rename, stat, writeFile } from 'node:fs/promises'
import { dirname, join } from 'node:path'
import { assertSafeId } from './ids.js'
import { NotFoundError } from './errors.js'

/**
 * Content storage seam. The local implementation is for development and
 * single-node deployments; the S3/MinIO adapter implements the same interface
 * without changing the document service.
 */
export interface BlobStore {
  write(key: string, bytes: Uint8Array): Promise<{ sha256: string; sizeBytes: number }>
  read(key: string): Promise<Buffer>
  readRange(key: string, start: number, end: number): Promise<Buffer>
  size(key: string): Promise<number>
}

/** `t/<tenant>/d/<document>/v/<version>` — no user-controlled file names. */
export function blobKeyFor(tenantId: string, documentId: string, version: number): string {
  assertSafeId(tenantId, 'tenant id')
  assertSafeId(documentId, 'document id')
  if (!Number.isSafeInteger(version) || version < 1) throw new Error(`invalid version: ${version}`)
  return `t/${tenantId}/d/${documentId}/v/${version}`
}

export class LocalBlobStore implements BlobStore {
  constructor(private readonly baseDir: string) {}

  private pathFor(key: string): string {
    const parts = key.split('/')
    if (
      parts.length === 0 ||
      parts.some((part) => part === '.' || part === '..' || !/^[A-Za-z0-9._-]+$/.test(part))
    ) {
      throw new Error(`invalid blob key: ${key}`)
    }
    return join(this.baseDir, ...parts)
  }

  async write(key: string, bytes: Uint8Array): Promise<{ sha256: string; sizeBytes: number }> {
    const path = this.pathFor(key)
    await mkdir(dirname(path), { recursive: true })
    const temp = `${path}.${process.pid}.${randomUUID()}.tmp`
    await writeFile(temp, bytes, { flag: 'wx' })
    await rename(temp, path)
    return {
      sha256: createHash('sha256').update(bytes).digest('hex'),
      sizeBytes: bytes.byteLength,
    }
  }

  async read(key: string): Promise<Buffer> {
    try {
      return await readFile(this.pathFor(key))
    } catch (err) {
      if ((err as NodeJS.ErrnoException).code === 'ENOENT') throw new NotFoundError('blob missing')
      throw err
    }
  }

  async readRange(key: string, start: number, end: number): Promise<Buffer> {
    const path = this.pathFor(key)
    const handle = await open(path, 'r')
    try {
      const length = end - start + 1
      const buffer = Buffer.alloc(length)
      const { bytesRead } = await handle.read(buffer, 0, length, start)
      return buffer.subarray(0, bytesRead)
    } finally {
      await handle.close()
    }
  }

  async size(key: string): Promise<number> {
    try {
      return (await stat(this.pathFor(key))).size
    } catch (err) {
      if ((err as NodeJS.ErrnoException).code === 'ENOENT') throw new NotFoundError('blob missing')
      throw err
    }
  }
}
