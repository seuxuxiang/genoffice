/**
 * Virtual document paths.
 *
 * The docs renderer historically keyed a document by its absolute OS path. The
 * web bridge keeps that shape but points it at a stable, tenant-scoped document
 * id instead, so renderer code such as `basename(path)` and `.docx` checks keep
 * working without teaching every editor about the server.
 */

const VIRTUAL_PATH_RE = /^genoffice-doc:\/\/([A-Za-z0-9][A-Za-z0-9_-]{0,63})\/[^/]+\.docx$/i
const SAFE_ID_RE = /^[A-Za-z0-9][A-Za-z0-9_-]{0,63}$/

function safeFileName(name: string | undefined): string {
  if (!name) return 'document.docx'
  const base = name.split(/[\\/]/).pop() ?? ''
  const cleaned = base
    .replace(/[\u0000-\u001f\u007f<>:"|?*]/g, '_')
    .trim()
    .slice(0, 120)
  if (!cleaned || cleaned === '.' || cleaned === '..') return 'document.docx'
  return /\.docx$/i.test(cleaned) ? cleaned : `${cleaned}.docx`
}

/** Stable path for one document id. The suffix keeps extension-based UI code working. */
export function documentVirtualPath(id: string, name?: string): string {
  if (!SAFE_ID_RE.test(id)) throw new Error(`invalid document id: ${id}`)
  return `genoffice-doc://${id}/${safeFileName(name)}`
}

/** The document id behind a virtual path, or null for a real OS path. */
export function parseDocumentVirtualPath(value: string): string | null {
  return VIRTUAL_PATH_RE.exec(value.trim())?.[1] ?? null
}
