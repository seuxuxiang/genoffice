/**
 * Browser stand-ins for the Electron main-process helpers every editor used:
 * native open/save dialogs, one-shot data URLs, and the boot error page.
 */

/**
 * `crypto.randomUUID` only exists in a secure context. A self-hosted deployment
 * reached over plain HTTP on a LAN address is not one, and the editors call it
 * for ids; derive the same v4 UUID from `getRandomValues` when it is missing.
 */
export function installRandomUuid(): void {
  const crypto = globalThis.crypto as (Crypto & { randomUUID?: () => string }) | undefined
  if (!crypto || typeof crypto.randomUUID === 'function' || !crypto.getRandomValues) return
  crypto.randomUUID = (() => {
    const bytes = new Uint8Array(16)
    crypto.getRandomValues(bytes)
    bytes[6] = (bytes[6]! & 0x0f) | 0x40
    bytes[8] = (bytes[8]! & 0x3f) | 0x80
    const hex = Array.from(bytes, (byte) => byte.toString(16).padStart(2, '0')).join('')
    return `${hex.slice(0, 8)}-${hex.slice(8, 12)}-${hex.slice(12, 16)}-${hex.slice(16, 20)}-${hex.slice(20)}`
  }) as Crypto['randomUUID']
}

/** Ask the reader for a file with the platform picker; null when canceled. */
export function pickFile(accept: string, multiple = false): Promise<File[]> {  return new Promise((resolve) => {
    const input = document.createElement('input')
    input.type = 'file'
    input.accept = accept
    input.multiple = multiple
    input.style.display = 'none'
    let settled = false
    const finish = (files: File[]): void => {
      if (settled) return
      settled = true
      input.remove()
      resolve(files)
    }
    input.addEventListener('change', () => finish(Array.from(input.files ?? [])))
    input.addEventListener('cancel', () => finish([]))
    document.body.appendChild(input)
    input.click()
  })
}

/** The one-shot URL editors hand to their loaders in place of a data: URL. */
export function bytesUrl(bytes: Uint8Array | ArrayBuffer, mime: string): string {
  const blob = bytes instanceof Uint8Array ? new Blob([bytes as BlobPart], { type: mime }) : new Blob([bytes], { type: mime })
  return URL.createObjectURL(blob)
}

export function textBytesUrl(text: string, mime = 'text/plain; charset=utf-8'): string {
  return URL.createObjectURL(new Blob([text], { type: mime }))
}

export async function readFileBytes(file: File): Promise<Uint8Array> {
  return new Uint8Array(await file.arrayBuffer())
}

/** Hand bytes to the browser's download shelf (the web answer to Save As). */
export function downloadBytes(name: string, bytes: Uint8Array | ArrayBuffer, mime = 'application/octet-stream'): void {
  const url = bytesUrl(bytes, mime)
  const anchor = document.createElement('a')
  anchor.href = url
  anchor.download = name
  document.body.appendChild(anchor)
  anchor.click()
  anchor.remove()
  setTimeout(() => URL.revokeObjectURL(url), 10_000)
}

export function downloadText(name: string, text: string, mime = 'text/plain; charset=utf-8'): void {
  downloadBytes(name, new TextEncoder().encode(text), mime)
}

/** Replace the page with a readable failure instead of a blank editor. */
export function showBootError(error: unknown): void {
  const message = error instanceof Error ? error.message : String(error)
  console.error('[genoffice] boot failed:', error)
  const render = (): void => {
    let host = document.getElementById('genoffice-boot-error')
    if (!host) {
      host = document.createElement('div')
      host.id = 'genoffice-boot-error'
      host.setAttribute('role', 'alert')
      host.style.cssText = [
        'position:fixed',
        'inset:0',
        'z-index:2147483647',
        'display:flex',
        'flex-direction:column',
        'align-items:center',
        'justify-content:center',
        'gap:12px',
        'padding:32px',
        'font:14px/1.6 system-ui, -apple-system, "Segoe UI", sans-serif',
        'background:Canvas',
        'color:CanvasText',
        'text-align:center',
      ].join(';')
      const title = document.createElement('h1')
      title.textContent = '无法打开文档'
      title.style.cssText = 'font-size:20px;margin:0'
      const body = document.createElement('p')
      body.textContent = message
      body.style.cssText = 'margin:0;max-width:640px;color:color-mix(in srgb, CanvasText 70%, transparent)'
      const link = document.createElement('a')
      link.href = '/'
      link.textContent = '返回文件列表'
      link.style.cssText = 'color:LinkText;text-decoration:underline'
      host.append(title, body, link)
      document.body.appendChild(host)
    }
  }
  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', render, { once: true })
  } else {
    render()
  }
}
