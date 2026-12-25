import { createHash } from 'node:crypto'
import type { S3Client } from '@aws-sdk/client-s3'
import { describe, expect, it } from 'vitest'
import { NotFoundError } from '../src/errors'
import { S3BlobStore } from '../src/s3-blob-store'

interface SentCommand {
  constructor: { name: string }
  input: Record<string, unknown>
}

function fakeClient(handler: (command: SentCommand) => unknown): {
  client: S3Client
  sent: SentCommand[]
} {
  const sent: SentCommand[] = []
  const client = {
    async send(command: SentCommand) {
      sent.push(command)
      return handler(command)
    },
  } as unknown as S3Client
  return { client, sent }
}

describe('S3BlobStore', () => {
  it('puts bytes and reports their digest', async () => {
    const { client, sent } = fakeClient(() => ({}))
    const store = new S3BlobStore(client, 'docs')

    const bytes = Buffer.from('hello')
    const result = await store.write('t/t1/d/doc1/v/1', bytes)

    expect(result).toEqual({
      sha256: createHash('sha256').update(bytes).digest('hex'),
      sizeBytes: 5,
    })
    expect(sent).toHaveLength(1)
    expect(sent[0].constructor.name).toBe('PutObjectCommand')
    expect(sent[0].input).toMatchObject({
      Bucket: 'docs',
      Key: 't/t1/d/doc1/v/1',
      Body: bytes,
      ContentLength: 5,
    })
  })

  it('reads a byte range through GetObject', async () => {
    const { client, sent } = fakeClient(() => ({
      Body: { transformToByteArray: async () => new Uint8Array(Buffer.from('world')) },
    }))
    const store = new S3BlobStore(client, 'docs')

    const chunk = await store.readRange('t/t1/d/doc1/v/1', 6, 10)

    expect(chunk.toString()).toBe('world')
    expect(sent[0].constructor.name).toBe('GetObjectCommand')
    expect(sent[0].input).toMatchObject({
      Bucket: 'docs',
      Key: 't/t1/d/doc1/v/1',
      Range: 'bytes=6-10',
    })
  })

  it('reads from an offset to the end when no end is given', async () => {
    const { client, sent } = fakeClient(() => ({
      Body: { transformToByteArray: async () => new Uint8Array(Buffer.from('tail')) },
    }))
    const store = new S3BlobStore(client, 'docs')

    await store.read('t/t1/d/doc1/v/1')
    expect(sent[0].input).toMatchObject({ Range: 'bytes=0-' })
  })

  it('maps a missing object to NotFoundError', async () => {
    const missing = Object.assign(new Error('no such key'), { name: 'NoSuchKey' })
    const { client } = fakeClient(() => {
      throw missing
    })
    const store = new S3BlobStore(client, 'docs')

    await expect(store.read('t/t1/d/doc1/v/1')).rejects.toBeInstanceOf(NotFoundError)
  })

  it('reports object size from HeadObject', async () => {
    const { client, sent } = fakeClient(() => ({ ContentLength: 42 }))
    const store = new S3BlobStore(client, 'docs')

    await expect(store.size('t/t1/d/doc1/v/1')).resolves.toBe(42)
    expect(sent[0].constructor.name).toBe('HeadObjectCommand')
  })

  it('maps a 404 HeadObject to NotFoundError', async () => {
    const { client } = fakeClient(() => {
      throw Object.assign(new Error('gone'), { $metadata: { httpStatusCode: 404 } })
    })
    const store = new S3BlobStore(client, 'docs')

    await expect(store.size('t/t1/d/doc1/v/1')).rejects.toBeInstanceOf(NotFoundError)
  })

  it('rejects keys that escape the tenant namespace', async () => {
    const { client, sent } = fakeClient(() => ({}))
    const store = new S3BlobStore(client, 'docs')

    await expect(store.read('t/t1/d/../v/1')).rejects.toThrow(/invalid blob key/)
    await expect(store.read('t/t1 d/doc1/v/1')).rejects.toThrow(/invalid blob key/)
    expect(sent).toHaveLength(0)
  })
})
