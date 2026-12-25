import type { DocumentMeta, HostAppId } from '@genoffice/host-contract'
import { documentVirtualPath } from '@genoffice/host-contract'
import type { DocumentClient } from './documents'

/**
 * The document an editor tab has open: the server copy it started from, the
 * version it is allowed to overwrite, and the virtual path the renderer uses in
 * place of a filesystem path.
 */
export class WebDocumentSession {
  private meta: DocumentMeta
  private bytes: Uint8Array | null

  constructor(
    private readonly client: DocumentClient,
    meta: DocumentMeta,
    bytes: Uint8Array | null = null,
  ) {
    this.meta = meta
    this.bytes = bytes
  }

  get id(): string {
    return this.meta.id
  }

  get name(): string {
    return this.meta.name
  }

  get version(): number {
    return this.meta.version
  }

  get path(): string {
    return documentVirtualPath(this.meta.id, this.meta.name)
  }

  get info(): DocumentMeta {
    return this.meta
  }

  /** The bytes this tab opened with (fetched once, then remembered). */
  async read(): Promise<Uint8Array> {
    if (!this.bytes) this.bytes = (await this.client.read(this.meta.id)).bytes
    return this.bytes
  }

  /** Persist `data` against the version this tab holds; bumps the version. */
  async save(data: BodyInit, mime?: string): Promise<DocumentMeta> {
    this.meta = await this.client.update(this.meta.id, data, this.meta.version, mime)
    if (data instanceof Blob) this.bytes = new Uint8Array(await data.arrayBuffer())
    else if (data instanceof ArrayBuffer) this.bytes = new Uint8Array(data)
    else if (ArrayBuffer.isView(data)) {
      const view = data as ArrayBufferView
      this.bytes = new Uint8Array(view.buffer.slice(view.byteOffset, view.byteOffset + view.byteLength))
    } else if (typeof data === 'string') {
      this.bytes = new TextEncoder().encode(data)
    }
    return this.meta
  }

  async rename(name: string): Promise<DocumentMeta> {
    this.meta = await this.client.rename(this.meta.id, name)
    return this.meta
  }

  /** A newer server copy won (another tab saved): adopt it and report the path. */
  adopt(meta: DocumentMeta): string {
    this.meta = meta
    this.bytes = null
    return this.path
  }
}

/** The document named by `?doc=<id>`, else the newest one this app owns. */
export async function bootDocument(
  client: DocumentClient,
  appId: HostAppId,
  query: URLSearchParams = new URLSearchParams(globalThis.location?.search ?? ''),
): Promise<WebDocumentSession | null> {
  const id = query.get('doc')
  if (id) {
    const [meta, content] = await Promise.all([client.get(id), client.read(id)])
    return new WebDocumentSession(client, meta, content.bytes)
  }
  const page = await client.list({ app: appId, limit: 1 })
  const newest = page.items[0]
  if (!newest) return null
  const content = await client.read(newest.id)
  return new WebDocumentSession(client, newest, content.bytes)
}

/** An empty document that has never been saved; the editor saves it on first ⌘S. */
export async function createDocument(
  client: DocumentClient,
  input: { name: string; appId: HostAppId; data: BodyInit; mime?: string },
): Promise<WebDocumentSession> {
  const meta = await client.create(input)
  return new WebDocumentSession(client, meta)
}
