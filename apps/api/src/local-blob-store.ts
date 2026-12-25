import { mkdir, readFile, rename, rm, stat, writeFile } from 'node:fs/promises'
import { dirname, join } from 'node:path'
import { notFound } from './errors.js'
import type { BlobStore } from './blob-store.js'

/**
 * Blobs live outside the relational store so the API never buffers documents in
 * the database. Writes are temp-file + rename, so readers never see a partial body.
 */
export class LocalBlobStore implements BlobStore {
  constructor(private readonly root: string) {}

  private pathFor(key: string): string {
    const segments = key.split('/').map((segment) => {
      if (!segment || segment === '.' || segment === '..' || /[\\\u0000]/.test(segment)) {
        throw notFound('blob key is not valid')
      }
      return segment
    })
    return join(this.root, ...segments)
  }

  async write(key: string, bytes: Uint8Array): Promise<void> {
    const target = this.pathFor(key)
    await mkdir(dirname(target), { recursive: true })
    const temp = `${target}.${process.pid}.${Date.now()}.tmp`
    await writeFile(temp, bytes)
    await rename(temp, target)
  }

  async read(key: string): Promise<Uint8Array> {
    try {
      return new Uint8Array(await readFile(this.pathFor(key)))
    } catch (error) {
      throw missing(error)
    }
  }

  async readRange(key: string, start: number, end: number): Promise<Uint8Array> {
    const bytes = await this.read(key)
    return bytes.subarray(start, end)
  }

  async size(key: string): Promise<number> {
    try {
      return (await stat(this.pathFor(key))).size
    } catch (error) {
      throw missing(error)
    }
  }

  async remove(key: string): Promise<void> {
    await rm(this.pathFor(key), { force: true })
  }
}

function missing(error: unknown): unknown {
  const code = (error as { code?: string } | null)?.code
  return code === 'ENOENT' ? notFound('document content is missing') : error
}
