import { describe, expect, it } from 'vitest'
import { documentVirtualPath, parseDocumentVirtualPath } from '../src/paths'

describe('document virtual paths', () => {
  it('keeps the document name so tabs can show it', () => {
    expect(documentVirtualPath('doc-1', 'report.docx')).toBe('genoffice-doc://doc-1/report.docx')
    expect(documentVirtualPath('doc-1', 'Q3 报告')).toBe('genoffice-doc://doc-1/Q3 报告.docx')
  })

  it('strips directories and unsafe characters', () => {
    expect(documentVirtualPath('doc-1', 'C:\\tmp\\a.docx')).toBe('genoffice-doc://doc-1/a.docx')
    expect(documentVirtualPath('doc-1', '../etc/passwd')).toBe('genoffice-doc://doc-1/passwd.docx')
    expect(documentVirtualPath('doc-1', 'a:b*c?.docx')).toBe('genoffice-doc://doc-1/a_b_c_.docx')
  })

  it('falls back to a default name', () => {
    expect(documentVirtualPath('doc-1')).toBe('genoffice-doc://doc-1/document.docx')
    expect(documentVirtualPath('doc-1', '   ')).toBe('genoffice-doc://doc-1/document.docx')
  })

  it('round-trips the document id', () => {
    const path = documentVirtualPath('9b5f-2c', 'notes.docx')
    expect(parseDocumentVirtualPath(path)).toBe('9b5f-2c')
  })

  it('rejects paths that do not carry a document id', () => {
    expect(parseDocumentVirtualPath('genoffice-doc://doc-1')).toBeNull()
    expect(parseDocumentVirtualPath('genoffice-doc://doc-1/a.txt')).toBeNull()
    expect(parseDocumentVirtualPath('genoffice-doc://bad id/a.docx')).toBeNull()
    expect(parseDocumentVirtualPath('file:///tmp/a.docx')).toBeNull()
  })
})
