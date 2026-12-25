import { describe, expect, it } from 'vitest'
import { readCsrfCookie, resolveCsrf } from '../src/csrf'

describe('csrf helpers', () => {
  it('reads the csrf cookie out of a cookie string', () => {
    expect(readCsrfCookie('a=1; genoffice_csrf=tok-1; b=2')).toBe('tok-1')
    expect(readCsrfCookie('genoffice_csrf=tok%2F2')).toBe('tok/2')
  })

  it('ignores missing cookies and non-browser hosts', () => {
    expect(readCsrfCookie('a=1; b=2')).toBeNull()
    expect(readCsrfCookie('')).toBeNull()
    expect(readCsrfCookie()).toBeNull()
  })

  it('prefers an explicit provider over the cookie', () => {
    expect(resolveCsrf(() => 'from-provider')).toBe('from-provider')
    expect(resolveCsrf(() => null)).toBeNull()
  })
})
