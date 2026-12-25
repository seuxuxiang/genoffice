import { describe, expect, it } from 'vitest'
import { createAuthClient } from '../src/auth-client'
import { HostRpcError } from '../src/transport'

function json(body: unknown, status = 200): Response {
  return new Response(JSON.stringify(body), {
    status,
    headers: { 'content-type': 'application/json' },
  })
}

describe('createAuthClient', () => {
  it('reads the public auth metadata', async () => {
    const calls: string[] = []
    const fakeFetch = (async (url: string | URL | Request) => {
      calls.push(String(url))
      return json({ mode: 'oidc', issuer: 'https://idp.test', audience: 'genoffice' })
    }) as unknown as typeof fetch

    const client = createAuthClient({ baseUrl: '/base', fetch: fakeFetch })
    await expect(client.config()).resolves.toEqual({
      mode: 'oidc',
      issuer: 'https://idp.test',
      audience: 'genoffice',
    })
    expect(calls).toEqual(['/base/api/auth/config'])
  })

  it('exchanges an OIDC token for a session', async () => {
    const calls: Array<{ url: string; init?: RequestInit }> = []
    const fakeFetch = (async (url: string | URL | Request, init?: RequestInit) => {
      calls.push({ url: String(url), init })
      return json({
        context: {
          tenantId: 't1',
          userId: 'alice@example.com',
          roles: ['editor'],
          requestId: 'req-1',
        },
        csrfToken: 'csrf-1',
      })
    }) as unknown as typeof fetch

    const client = createAuthClient({ fetch: fakeFetch })
    const session = await client.exchange('oidc-token')

    expect(session.csrfToken).toBe('csrf-1')
    expect(session.context.tenantId).toBe('t1')
    expect(calls[0].url).toBe('/api/auth/session')
    expect(calls[0].init?.method).toBe('POST')
    expect(JSON.parse(String(calls[0].init?.body))).toEqual({ token: 'oidc-token' })
    expect(calls[0].init?.credentials).toBe('include')
  })

  it('logs out with an empty response body', async () => {
    const calls: Array<{ url: string; init?: RequestInit }> = []
    const fakeFetch = (async (url: string | URL | Request, init?: RequestInit) => {
      calls.push({ url: String(url), init })
      return new Response(null, { status: 204 })
    }) as unknown as typeof fetch

    const client = createAuthClient({ fetch: fakeFetch })
    await expect(client.logout()).resolves.toBeUndefined()
    expect(calls[0].url).toBe('/api/auth/logout')
    expect(calls[0].init?.method).toBe('POST')
  })

  it('surfaces server errors as HostRpcError', async () => {
    const fakeFetch = (async () =>
      json({ error: { code: 'invalid_token', message: 'bad token' } }, 401)) as unknown as typeof fetch

    const client = createAuthClient({ fetch: fakeFetch })
    const error = await client.exchange('nope').catch((err: unknown) => err)
    expect(error).toBeInstanceOf(HostRpcError)
    expect((error as HostRpcError).code).toBe('invalid_token')
    expect((error as HostRpcError).status).toBe(401)
  })
})
