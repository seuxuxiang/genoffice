import { describe, expect, it } from 'vitest'
import {
  appForDocumentName,
  basenameOf,
  documentEtag,
  documentVirtualPath,
  extensionOf,
  HOST_APPS,
  hostApp,
  isDocumentVirtualPath,
  isValidDocumentName,
  mimeForDocumentName,
  parseDocumentVirtualPath,
  parseEtagVersion,
  sanitizeDocumentName,
} from '../src/index'

describe('document virtual paths', () => {
  it('round-trips a name with CJK characters', () => {
    const path = documentVirtualPath('doc_123', '季度报告（终稿）.docx')
    expect(path).toBe('genoffice-doc://doc_123/季度报告（终稿）.docx')
    expect(parseDocumentVirtualPath(path)).toEqual({ id: 'doc_123', name: '季度报告（终稿）.docx' })
  })

  it('drops characters a file name cannot hold', () => {
    expect(sanitizeDocumentName('a/b\\c:d*e?f"g<h>i|j')).toBe('a-b-c-d-e-f-g-h-i-j')
    expect(sanitizeDocumentName('  report.docx  ')).toBe('report.docx')
    expect(sanitizeDocumentName('...hidden')).toBe('hidden')
    expect(sanitizeDocumentName('   ')).toBe('untitled')
  })

  it('rejects look-alike paths', () => {
    expect(parseDocumentVirtualPath('genoffice-doc://')).toBeNull()
    expect(parseDocumentVirtualPath('genoffice-doc://only-id')).toBeNull()
    expect(parseDocumentVirtualPath('file:///tmp/a.docx')).toBeNull()
    expect(isDocumentVirtualPath(42)).toBe(false)
  })
})

describe('apps and MIME types', () => {
  it('maps document names to their editor', () => {
    expect(appForDocumentName('deck.PPTX')?.id).toBe('slides')
    expect(appForDocumentName('notes.md')?.id).toBe('markdown')
    expect(appForDocumentName('unknown.bin')).toBeNull()
    expect(hostApp('sheets')?.extensions).toContain('csv')
    expect(hostApp('nope')).toBeNull()
  })

  it('serves known documents with their MIME type', () => {
    expect(mimeForDocumentName('a.docx')).toContain('wordprocessingml')
    expect(mimeForDocumentName('a.pdf')).toBe('application/pdf')
    expect(mimeForDocumentName('a.zzz')).toBe('application/octet-stream')
  })

  it('exposes a unique path per app', () => {
    const paths = HOST_APPS.map((app) => app.path)
    expect(new Set(paths).size).toBe(HOST_APPS.length)
    for (const path of paths) expect(path.endsWith('/')).toBe(true)
  })
})

describe('names and ETags', () => {
  it('only accepts names with an extension', () => {
    expect(isValidDocumentName('report.docx')).toBe(true)
    expect(isValidDocumentName('no-extension')).toBe(false)
    expect(isValidDocumentName('a/b.docx')).toBe(false)
    // surrounding blanks are trimmed, not rejected
    expect(isValidDocumentName('  spaced.docx ')).toBe(true)
  })

  it('formats and parses versions', () => {
    expect(documentEtag(7)).toBe('"v7"')
    expect(parseEtagVersion('"v7"')).toBe(7)
    expect(parseEtagVersion('7')).toBe(7)
    expect(parseEtagVersion('W/"v7"')).toBeNull()
    expect(parseEtagVersion(null)).toBeNull()
  })

  it('takes the base name of either kind of path', () => {
    expect(basenameOf('/tmp/a/report.docx')).toBe('report.docx')
    expect(basenameOf('report.docx')).toBe('report.docx')
    expect(extensionOf('report.DOCX')).toBe('docx')
    expect(extensionOf('noext')).toBe('')
  })
})
