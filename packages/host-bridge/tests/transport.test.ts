import { describe, expect, it } from 'vitest'
import { createHttpTransport, HostRpcError } from '../src/transport'

function json(body: unknown, status = 200): Response {
  return new Response(JSON.stringify(body), {
    status,
    headers: { 'content-type': 'application/json' },
  })
}

describe('createHttpTransport', () => {
  it('posts a channel call and returns its result', async () => {
    const calls: Array<{ url: string; init?: RequestInit }> = []
    const fakeFetch = (async (url: string | URL | Request, init?: RequestInit) => {
      calls.push({ url: String(url), init })
      return json({ ok: true, result: 'zh' })
    }) as unknown as typeof fetch

    const transport = createHttpTransport({
      baseUrl: '/base/',
      fetch: fakeFetch,
      headers: () => ({ 'x-genoffice-tenant': 't1' }),
    })

    await expect(transport.invoke('app:get-language')).resolves.toBe('zh')
    expect(calls).toHaveLength(1)
    expect(calls[0].url).toBe('/base/api/rpc')
    expect(calls[0].init?.method).toBe('POST')
    expect(JSON.parse(String(calls[0].init?.body))).toEqual({
      c: 'app:get-language',
      a: [],
    })
    expect((calls[0].init?.headers as Record<string, string>)['x-genoffice-tenant']).toBe('t1')
  })

  it('turns a failed envelope into a typed error', async () => {
    const fakeFetch = (async () =>
      json({
        ok: false,
        error: { code: 'unknown_channel', message: 'no such channel' },
      })) as unknown as typeof fetch

    const transport = createHttpTransport({ fetch: fakeFetch })
    await expect(transport.invoke('nope')).rejects.toMatchObject({
      code: 'unknown_channel',
      message: 'no such channel',
    })
  })

  it('carries the HTTP status on transport errors', async () => {
    const fakeFetch = (async () =>
      json({ error: { code: 'unauthorized', message: 'login first' } }, 401)) as unknown as typeof fetch

    const transport = createHttpTransport({ fetch: fakeFetch })
    const error = await transport.invoke('app:get-language').catch((err: unknown) => err)
    expect(error).toBeInstanceOf(HostRpcError)
    expect((error as HostRpcError).status).toBe(401)
  })

  it('adds the CSRF header for cookie-authenticated writes', async () => {
    const calls: Array<{ url: string; init?: RequestInit }> = []
    const fakeFetch = (async (url: string | URL | Request, init?: RequestInit) => {
      calls.push({ url: String(url), init })
      return json({ ok: true, result: null })
    }) as unknown as typeof fetch

    const transport = createHttpTransport({ fetch: fakeFetch })
    await transport.invoke('docs:noop')
    expect((calls[0].init?.headers as Record<string, string>)['x-genoffice-csrf']).toBeUndefined()

    const withCsrf = createHttpTransport({ fetch: fakeFetch, csrf: () => 'tok-1' })
    await withCsrf.invoke('docs:noop')
    expect((calls[1].init?.headers as Record<string, string>)['x-genoffice-csrf']).toBe('tok-1')
  })

  it('fans out push events to subscribers and stops after unsubscribe', () => {
    const transport = createHttpTransport({
      fetch: (async () => json({ ok: true, result: null })) as unknown as typeof fetch,
    })
    const seen: unknown[] = []
    const off = transport.on('docs:changed', (payload) => seen.push(payload))
    transport.emit('docs:changed', { id: 'doc-1' })
    off()
    transport.emit('docs:changed', { id: 'doc-2' })
    expect(seen).toEqual([{ id: 'doc-1' }])
  })
})
