import { createAuthClient } from '@genoffice/host-bridge'
import { installWebDesktop } from './web-host'

/**
 * Some Chromium builds (and non-secure origins) expose `crypto` without
 * `randomUUID`, which the agent transport uses for request ids. Fill it before
 * the editor mounts instead of forking the transport.
 */
function ensureRandomUUID(): void {
  const webCrypto = globalThis.crypto as (Crypto & { randomUUID?: () => string }) | undefined
  if (!webCrypto || typeof webCrypto.randomUUID === 'function') return
  Object.defineProperty(webCrypto, 'randomUUID', {
    configurable: true,
    value: (): string => {
      const bytes = new Uint8Array(16)
      if (typeof webCrypto.getRandomValues === 'function') webCrypto.getRandomValues(bytes)
      else for (let i = 0; i < bytes.length; i += 1) bytes[i] = Math.floor(Math.random() * 256)
      bytes[6] = (bytes[6] & 0x0f) | 0x40
      bytes[8] = (bytes[8] & 0x3f) | 0x80
      const hex = Array.from(bytes, (byte) => byte.toString(16).padStart(2, '0')).join('')
      return `${hex.slice(0, 8)}-${hex.slice(8, 12)}-${hex.slice(12, 16)}-${hex.slice(16, 20)}-${hex.slice(20)}`
    },
  })
}

function showBootError(error: unknown): void {
  const box = document.getElementById('web-boot-error')
  if (!box) return
  const message = error instanceof Error ? (error.stack ?? error.message) : String(error)
  box.textContent = message
  box.style.display = 'block'
  console.error('[web] boot failed', error)
}

window.addEventListener('error', (event) => showBootError(event.error ?? event.message))
window.addEventListener('unhandledrejection', (event) => showBootError(event.reason))

/**
 * In OIDC deployments the API requires a session cookie; send the browser
 * through the server's BFF login before the editor mounts. Dev mode skips this.
 */
async function ensureAuthenticated(): Promise<void> {
  const config = await createAuthClient()
    .config()
    .catch(() => null)
  if (!config || config.mode !== 'oidc') return

  const me = await fetch('/api/me', { credentials: 'include' })
  if (me.ok) return

  if (!config.loginUrl) {
    throw new Error('OIDC 已启用，但服务端缺少 OIDC_CLIENT_ID，无法发起登录')
  }
  const here = `${window.location.pathname}${window.location.search}`
  window.location.assign(`${config.loginUrl}?returnTo=${encodeURIComponent(here)}`)
  // Keep the editor from mounting while the browser navigates away.
  await new Promise<never>(() => {})
}

async function boot(): Promise<void> {
  try {
    ensureRandomUUID()
    await ensureAuthenticated()
    // Must run before the editor module evaluates: it reads window.desktop on mount.
    installWebDesktop()
    await import('./main')
  } catch (error) {
    showBootError(error)
  }
}

void boot()
