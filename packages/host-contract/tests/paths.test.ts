import { describe, expect, it } from 'vitest'
import { documentVirtualPath, parseDocumentVirtualPath } from '../src/index'

describe('virtual document paths', () => {
  it('round-trips a document id', () => {
    const id = '2f1c8f0e-1f0a-4d6f-9f1c-8a0b6c5d4e3f'
    const path = documentVirtualPath(id)
    expect(path).toBe(`genoffice-doc://${id}/document.docx`)
    expect(parseDocumentVirtualPath(path)).toBe(id)
  })

  it('keeps a .docx-looking path so extension checks still pass', () => {
    expect(documentVirtualPath('doc-1').endsWith('.docx')).toBe(true)
  })

  it('uses the document name as the last segment', () => {
    const path = documentVirtualPath('doc-1', '季度 报告')
    expect(path).toBe('genoffice-doc://doc-1/季度 报告.docx')
    expect(parseDocumentVirtualPath(path)).toBe('doc-1')
  })

  it('strips directories and unsafe characters from the name', () => {
    expect(documentVirtualPath('doc-1', '../../etc/passwd')).toBe(
      'genoffice-doc://doc-1/passwd.docx',
    )
    expect(documentVirtualPath('doc-1', 'a<b>.docx')).toBe('genoffice-doc://doc-1/a_b_.docx')
  })

  it('rejects unsafe ids', () => {
    expect(() => documentVirtualPath('../../etc/passwd')).toThrow()
    expect(() => documentVirtualPath('')).toThrow()
  })

  it('returns null for a real OS path', () => {
    expect(parseDocumentVirtualPath('/Users/me/report.docx')).toBeNull()
    expect(parseDocumentVirtualPath('C:\\docs\\report.docx')).toBeNull()
  })
})
