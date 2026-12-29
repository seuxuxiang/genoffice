/**
 * Shared by the browser host bridge and the API server.
 * A document lives on the server, so `genoffice-doc://<id>/<name>` stands in for
 * the filesystem path the desktop editors used to receive.
 */

export const DOCUMENT_PATH_SCHEME = 'genoffice-doc://'

export type HostAppId = 'docs' | 'sheets' | 'slides' | 'pdf' | 'markdown' | 'html' | 'whiteboard'

export interface HostAppInfo {
  id: HostAppId
  name: string
  description: string
  path: string
  extensions: readonly string[]
  mime: string
}

export const HOST_APPS: readonly HostAppInfo[] = [
  {
    id: 'docs',
    name: 'GenOffice Docs',
    description: 'AI 原生文字处理，编辑 .docx 文档',
    path: '/docs/',
    extensions: ['docx', 'dotx', 'doc'],
    mime: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  },
  {
    id: 'sheets',
    name: 'GenOffice Sheets',
    description: '表格编辑，支持 .xlsx 与 .csv',
    path: '/sheets/',
    extensions: ['xlsx', 'xlsm', 'csv'],
    mime: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  },
  {
    id: 'slides',
    name: 'GenOffice Slides',
    description: '演示文稿编辑，支持 .pptx',
    path: '/slides/',
    extensions: ['pptx', 'ppsx'],
    mime: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  },
  {
    id: 'pdf',
    name: 'GenOffice PDF',
    description: 'PDF 阅读与编辑，支持表单、批注与签名',
    path: '/pdf/',
    extensions: ['pdf'],
    mime: 'application/pdf',
  },
  {
    id: 'markdown',
    name: 'GenOffice Markdown',
    description: '带双链与实时预览的 Markdown 编辑器',
    path: '/markdown/',
    extensions: ['md', 'markdown', 'mdx'],
    mime: 'text/markdown; charset=utf-8',
  },
  {
    id: 'html',
    name: 'GenOffice HTML',
    description: 'HTML 页面编辑与实时预览',
    path: '/html/',
    extensions: ['html', 'htm'],
    mime: 'text/html; charset=utf-8',
  },
  {
    id: 'whiteboard',
    name: 'GenOffice Whiteboard',
    description: '无限画布，绘制示意图与自由白板',
    path: '/whiteboard/',
    extensions: ['board', 'whiteboard'],
    mime: 'application/json',
  },
]

export function hostApp(id: string): HostAppInfo | null {
  return HOST_APPS.find((app) => app.id === id) ?? null
}

export function appForDocumentName(name: string): HostAppInfo | null {
  const ext = extensionOf(name)
  if (!ext) return null
  return HOST_APPS.find((app) => app.extensions.includes(ext)) ?? null
}

export interface DocumentMeta {
  id: string
  appId: HostAppId
  name: string
  mime: string
  sizeBytes: number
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
  nextCursor?: string
}

export interface HostSession {
  tenantId: string
  userId: string
  displayName: string
  mode: 'dev' | 'proxy'
}

export interface HostApiErrorPayload {
  error: { code: string; message: string; details?: unknown }
}

const ILLEGAL_NAME_CHARS = /[\\/:*?"<>|\u0000-\u001f]/g

/** Only characters a file name cannot hold are dropped; CJK names survive. */
export function sanitizeDocumentName(name: string): string {
  const cleaned = name.normalize('NFC').replace(ILLEGAL_NAME_CHARS, '-').trim()
  const withoutDots = cleaned.replace(/^\.+/, '')
  return withoutDots === '' ? 'untitled' : withoutDots.slice(0, 200)
}

export function documentVirtualPath(id: string, name: string): string {
  return `${DOCUMENT_PATH_SCHEME}${id}/${sanitizeDocumentName(name)}`
}

export function parseDocumentVirtualPath(path: string): { id: string; name: string } | null {
  if (typeof path !== 'string' || !path.startsWith(DOCUMENT_PATH_SCHEME)) return null
  const rest = path.slice(DOCUMENT_PATH_SCHEME.length)
  const slash = rest.indexOf('/')
  if (slash <= 0) return null
  const id = rest.slice(0, slash)
  const name = rest.slice(slash + 1)
  return id !== '' && name !== '' ? { id, name } : null
}

export function extensionOf(name: string): string {
  const base = name.slice(name.lastIndexOf('/') + 1)
  const dot = base.lastIndexOf('.')
  return dot <= 0 ? '' : base.slice(dot + 1).toLowerCase()
}

export function documentEtag(version: number): string {
  return `"v${version}"`
}

export function parseEtagVersion(etag: string | null | undefined): number | null {
  if (!etag) return null
  const match = /^"?v?(\d+)"?$/.exec(etag.trim())
  return match ? Number(match[1]) : null
}

export function isValidDocumentName(name: string): boolean {
  if (typeof name !== 'string') return false
  const trimmed = name.trim()
  if (trimmed === '' || trimmed.length > 200) return false
  if (trimmed !== sanitizeDocumentName(trimmed)) return false
  return extensionOf(trimmed) !== ''
}

export function mimeForDocumentName(name: string): string {
  return appForDocumentName(name)?.mime ?? 'application/octet-stream'
}
