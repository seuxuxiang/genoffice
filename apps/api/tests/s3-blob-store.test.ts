import { describe, expect, it } from 'vitest'
import { S3BlobStore } from '../src/s3-blob-store.js'

class PutObjectCommand {
  constructor(readonly input: Record<string, unknown>) {}
}
class GetObjectCommand {
  constructor(readonly input: Record<string, unknown>) {}
}
class HeadObjectCommand {
  constructor(readonly input: Record<string, unknown>) {}
}

interface Stored {
  bytes: Uint8Array
}

function makeStore(): { store: S3BlobStore; objects: Map<string, Stored> } {
  const objects = new Map<string, Stored>()
  const client = {
    async send(command: unknown): Promise<Record<string, unknown>> {
      if (command instanceof PutObjectCommand) {
        objects.set(String(command.input.Key), { bytes: command.input.Body as Uint8Array })
        return {}
      }
      if (command instanceof GetObjectCommand) {
        const found = objects.get(String(command.input.Key))
        if (!found) throw Object.assign(new Error('missing'), { name: 'NoSuchKey' })
        const range = command.input.Range as string | undefined
        const match = range ? /^bytes=(\d+)-(\d+)$/.exec(range) : null
        const bytes = match
          ? found.bytes.subarray(Number(match[1]), Number(match[2]) + 1)
          : found.bytes
        return {
          Body: { transformToByteArray: async () => bytes },
          ContentLength: found.bytes.byteLength,
        }
      }
      if (command instanceof HeadObjectCommand) {
        const found = objects.get(String(command.input.Key))
        if (!found) throw Object.assign(new Error('missing'), { $metadata: { httpStatusCode: 404 } })
        return { ContentLength: found.bytes.byteLength }
      }
      throw new Error('unexpected command')
    },
  }
  const sdk = { PutObjectCommand, GetObjectCommand, HeadObjectCommand }
  return {
    store: new S3BlobStore(client, 'bucket-1', sdk as unknown as ConstructorParameters<typeof S3BlobStore>[2]),
    objects,
  }
}

const bytes = (text: string) => new TextEncoder().encode(text)

describe('S3BlobStore', () => {
  it('writes and reads an object', async () => {
    const { store, objects } = makeStore()
    await store.write('t/t1/d/doc_1/v/1', bytes('hello s3'))
    expect(objects.get('t/t1/d/doc_1/v/1')?.bytes.byteLength).toBe(8)
    expect(new TextDecoder().decode(await store.read('t/t1/d/doc_1/v/1'))).toBe('hello s3')
  })

  it('reads a byte range', async () => {
    const { store } = makeStore()
    await store.write('t/t1/d/doc_1/v/1', bytes('0123456789'))
    expect(new TextDecoder().decode(await store.readRange('t/t1/d/doc_1/v/1', 2, 6))).toBe('2345')
  })

  it('reports the object size without downloading the body', async () => {
    const { store } = makeStore()
    await store.write('t/t1/d/doc_1/v/1', bytes('123456'))
    expect(await store.size('t/t1/d/doc_1/v/1')).toBe(6)
  })

  it('maps a missing object to not_found', async () => {
    const { store } = makeStore()
    await expect(store.read('t/t1/d/doc_1/v/9')).rejects.toMatchObject({ code: 'not_found' })
    await expect(store.size('t/t1/d/doc_1/v/9')).rejects.toMatchObject({ code: 'not_found' })
  })

  it('rejects traversal segments in the key', async () => {
    const { store } = makeStore()
    await expect(store.write('t/t1/../v/1', bytes('x'))).rejects.toMatchObject({ code: 'not_found' })
  })
})
