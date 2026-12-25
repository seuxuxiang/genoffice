/**
 * Documents keep a path in the renderer's file API even when bytes live behind
 * HTTP. `genoffice-doc://<id>/<name>.docx` carries the id the API needs and the
 * name the title bar shows.
 */
const DOCX_EXT = '.docx'
/** path-hostile characters only: document names are display text and keep their script */
const UNSAFE = /[\\/:*?"<>|\u0000-\u001f\u007f]+/g
const ID = /^[A-Za-z0-9._-]+$/

export function documentVirtualPath(id: string, name?: string): string {
  return `genoffice-doc://${id}/${safeName(name)}`
}

function safeName(name: string | undefined): string {
  const leaf = (name ?? '').split(/[\\/]/).pop() ?? ''
  const cleaned = leaf.replace(UNSAFE, '_').replace(/\s+/g, ' ').trim().slice(0, 160)
  const name_ = cleaned || 'document'
  return name_.toLowerCase().endsWith(DOCX_EXT) ? name_ : `${name_}${DOCX_EXT}`
}

export function parseDocumentVirtualPath(path: string): string | null {
  const match = /^genoffice-doc:\/\/([^/]+)\/[^/]+\.docx$/i.exec(path)
  const id = match?.[1]
  return id && ID.test(id) ? id : null
}
