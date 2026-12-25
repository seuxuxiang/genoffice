/**
 * Contract shared by the browser host bridge and the API server.
 *
 * The desktop product hands every editor a file path plus bytes; in the B/S build
 * a document lives on the server, so a *virtual* path (`genoffice-doc://<id>/<name>`)
 * stands in for the filesystem path. Editors keep speaking paths, the host bridge
 * resolves them against the document API.
 */

export const DOCUMENT_PATH_SCHEME = 'genoffice-doc://'

/** Every editor the web build ships, in portal order. */
export type HostAppId = 'docs' | 'sheets' | 'slides' | 'pdf' | 'markdown' | 'html' | 'whiteboard'

export interface HostAppInfo {
  id: HostAppId
  /** product name shown on the portal */
  name: string
  /** one line describing what the editor is for */
  description: string
  /** absolute URL path the built app is served from */
  path: string
  /** document extensions (lower case, without the dot) */
  extensions: readonly string[]
  /** default MIME type of the primary extension */
  mime: string
}

export const HOST_APPS: readonly HostAppInfo[] = [
  {
    id: 'docs',
    name: 'GenOffice Docs',
    description: 'AI-native word processor for .docx documents',
    path: '/docs/',
    extensions: ['docx', 'dotx', 'doc'],
    mime: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  },
  {
    id: 'sheets',
    name: 'GenOffice Sheets',
    description: 'Spreadsheet editor for .xlsx workbooks and .csv files',
    path: '/sheets/',
    extensions: ['xlsx', 'xlsm', 'csv'],
    mime: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  },
  {
    id: 'slides',
    name: 'GenOffice Slides',
    description: 'Presentation editor for .pptx decks',
    path: '/slides/',
    extensions: ['pptx', 'ppsx'],
    mime: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  },
  {
    id: 'pdf',
    name: 'GenOffice PDF',
    description: 'PDF viewer and editor with forms, annotations and signing',
    path: '/pdf/',
    extensions: ['pdf'],
    mime: 'application/pdf',
  },
  {
    id: 'markdown',
    name: 'GenOffice Markdown',
    description: 'Markdown editor with wiki links and live preview',
    path: '/markdown/',
    extensions: ['md', 'markdown', 'mdx'],
    mime: 'text/markdown; charset=utf-8',
  },
  {
    id: 'html',
    name: 'GenOffice HTML',
    description: 'HTML page editor with a live, inspectable preview',
    path: '/html/',
    extensions: ['html', 'htm'],
    mime: 'text/html; charset=utf-8',
  },
  {
    id: 'whiteboard',
    name: 'GenOffice Whiteboard',
    description: 'Infinite canvas for diagrams and freeform boards',
    path: '/whiteboard/',
    extensions: ['board', 'whiteboard'],
    mime: 'application/json',
  },
]

export function hostApp(id: string): HostAppInfo | null {
  return HOST_APPS.find((app) => app.id === id) ?? null
}

/** The editor that owns a document name, or null when no editor claims it. */
export function appForDocumentName(name: string): HostAppInfo | null {
  const ext = extensionOf(name)
  if (!ext) return null
  return HOST_APPS.find((app) => app.extensions.includes(ext)) ?? null
}

// ---- documents (server-side model) ----

export interface DocumentMeta {
  id: string
  /** editor that owns the document; decides which app opens it */
  appId: HostAppId
  name: string
  mime: string
  sizeBytes: number
  /** monotonically increasing; the ETag is `"v<version>"` */
  version: number
  tenantId: string
  ownerId: string
  createdAt: number
  updatedAt: number
}

export interface DocumentVersionMeta {
  documentId: string
  version: number
  sizeBytes: number
  createdAt: number
  createdBy: string
}

export interface DocumentListPage {
  items: DocumentMeta[]
  /** opaque cursor for the next page; absent on the last page */
  nextCursor?: string
}

export interface HostSession {
  tenantId: string
  userId: string
  displayName: string
  /** how the session was created */
  mode: 'dev' | 'oidc' | 'proxy'
}

export interface HostApiErrorPayload {
  error: {
    code: HostApiErrorCode
    message: string
    details?: unknown
  }
}

export type HostApiErrorCode =
  | 'unauthorized'
  | 'forbidden'
  | 'csrf'
  | 'not-found'
  | 'conflict'
  | 'precondition-failed'
  | 'payload-too-large'
  | 'unsupported-media-type'
  | 'bad-request'
  | 'method-not-allowed'
  | 'internal'

/** RPC-style envelope used by `/api/rpc` so the bridge can drive host-only actions. */
export interface HostRpcRequest {
  method: string
  params?: unknown
}

// ---- virtual document paths ----

const ILLEGAL_NAME_CHARS = /[\\/:*?"<>|\u0000-\u001f]/g

/**
 * Make a display name safe to embed in a virtual path. Unicode (CJK included)
 * survives: only characters that are illegal in a file name are dropped.
 */
export function sanitizeDocumentName(name: string): string {
  const cleaned = name.normalize('NFC').replace(ILLEGAL_NAME_CHARS, '-').trim()
  const withoutDots = cleaned.replace(/^\.+/, '')
  return withoutDots === '' ? 'untitled' : withoutDots.slice(0, 200)
}

export function documentVirtualPath(id: string, name: string): string {
  return `${DOCUMENT_PATH_SCHEME}${id}/${sanitizeDocumentName(name)}`
}

export interface ParsedDocumentPath {
  id: string
  name: string
}

export function parseDocumentVirtualPath(path: string): ParsedDocumentPath | null {
  if (typeof path !== 'string' || !path.startsWith(DOCUMENT_PATH_SCHEME)) return null
  const rest = path.slice(DOCUMENT_PATH_SCHEME.length)
  const slash = rest.indexOf('/')
  if (slash <= 0) return null
  const id = rest.slice(0, slash)
  const name = rest.slice(slash + 1)
  if (id === '' || name === '') return null
  return { id, name }
}

export function isDocumentVirtualPath(path: unknown): path is string {
  return typeof path === 'string' && parseDocumentVirtualPath(path) !== null
}

export function extensionOf(name: string): string {
  const base = name.slice(name.lastIndexOf('/') + 1)
  const dot = base.lastIndexOf('.')
  return dot <= 0 ? '' : base.slice(dot + 1).toLowerCase()
}

export function basenameOf(path: string): string {
  const base = path.slice(path.lastIndexOf('/') + 1)
  return base === '' ? path : base
}

/** ETag of a document at `version`, exactly as the API sets it. */
export function documentEtag(version: number): string {
  return `"v${version}"`
}

/** Parse `If-Match: "v3"` (or a bare `3`) into a version number. */
export function parseEtagVersion(etag: string | null | undefined): number | null {
  if (!etag) return null
  const match = /^"?v?(\d+)"?$/.exec(etag.trim())
  return match ? Number(match[1]) : null
}

/** Whether `name` may be stored as a document name. */
export function isValidDocumentName(name: string): boolean {
  if (typeof name !== 'string') return false
  const trimmed = name.trim()
  if (trimmed === '' || trimmed.length > 200) return false
  if (trimmed !== sanitizeDocumentName(trimmed)) return false
  return extensionOf(trimmed) !== ''
}

/** MIME type the server serves a document with. */
export function mimeForDocumentName(name: string): string {
  return appForDocumentName(name)?.mime ?? 'application/octet-stream'
}
