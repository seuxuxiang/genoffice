import type { HostSession } from '@genoffice/host-contract'
import { HostRpcError } from './errors'
import { Transport, type TransportOptions } from './http'

export class SessionClient {
  private readonly transport: Transport

  constructor(options: TransportOptions = {}) {
    this.transport = new Transport(options)
  }

  async me(): Promise<HostSession | null> {
    try {
      return await this.transport.json<HostSession>('/api/me')
    } catch (error) {
      if (error instanceof HostRpcError && error.status === 401) return null
      throw error
    }
  }

  async login(input: { tenantId?: string; userId?: string } = {}): Promise<HostSession> {
    return this.transport.json<HostSession>('/api/auth/login', {
      method: 'POST',
      body: JSON.stringify(input),
      headers: { 'content-type': 'application/json' },
    })
  }

  async logout(): Promise<void> {
    await this.transport.send('/api/auth/logout', { method: 'POST' })
  }
}

export function createSessionClient(options: TransportOptions = {}): SessionClient {
  return new SessionClient(options)
}

/**
 * The session the page runs as. In `dev` auth the server issues one on first
 * contact, so a missing cookie is not an error — a real 401 is, and lands the
 * reader on the portal login.
 */
export async function requireSession(options: TransportOptions = {}): Promise<HostSession> {
  const client = new SessionClient(options)
  const session = await client.me()
  if (session) return session
  const loggedIn = await client.login()
  if (loggedIn) return loggedIn
  throw new HostRpcError(401, 'unauthorized', '会话已过期，请重新登录')
}
