import type { DocumentMeta, RequestContext } from '@genoffice/host-contract'
import { documentVirtualPath, parseDocumentVirtualPath } from '@genoffice/host-contract'
import { createDocumentClient, type DocumentClient } from '@genoffice/host-bridge'
import type { DesktopApi, DocFileInfo, OpenDocxResult } from '../shared/ipc'

/**
 * The browser half of the preload surface.
 *
 * The editor keeps calling `window.desktop.*`; here every call either maps onto
 * the document API, onto a browser primitive, or onto a safe no-op. Electron-only
 * features (native menus, templates folder, printing pipeline) answer with
 * neutral values rather than failing, so the UI renders unchanged.
 */

interface WebHostState {
  client: DocumentClient
  context: RequestContext | null
  /** last opened/saved document, for the no-argument calls (fileInfo, renameDoc) */
  activePath: string | null
  /** path → version we last read or wrote, used as If-Match */
  versions: Map<string, number>
  metas: Map<string, DocumentMeta>
}

const state: WebHostState = {
  client: createDocumentClient(),
  context: null,
  activePath: null,
  versions: new Map(),
  metas: new Map(),
}

const listeners = new Map<string, Set<(payload: unknown) => void>>()

function emit(channel: string, payload: unknown): void {
  for (const handler of listeners.get(channel) ?? []) handler(payload)
}

function on<T>(channel: string, handler: (payload: T) => void): () => void {
  const set = listeners.get(channel) ?? new Set<(payload: unknown) => void>()
  set.add(handler as (payload: unknown) => void)
  listeners.set(channel, set)
  return () => {
    set.delete(handler as (payload: unknown) => void)
  }
}

function virtualPath(meta: DocumentMeta): string {
  return documentVirtualPath(meta.id, meta.name)
}

function remember(meta: DocumentMeta, path = virtualPath(meta)): string {
  state.versions.set(path, meta.version)
  state.metas.set(path, meta)
  state.activePath = path
  return path
}

async function openDocument(id?: string | null): Promise<OpenDocxResult> {
  const target = id ?? (await newestDocumentId())
  if (!target) return null
  const { meta, bytes } = await state.client.open(target)
  const path = remember(meta)
  return {
    path,
    name: meta.name,
    // the editor fetches this exactly once; a blob URL keeps the body in the page
    dataUrl: URL.createObjectURL(new Blob([bytes as unknown as BlobPart], { type: meta.mime })),
    hash: meta.sha256,
  }
}

async function newestDocumentId(): Promise<string | null> {
  const page = await state.client.list({ limit: 1 })
  return page.documents[0]?.id ?? null
}

function download(name: string, bytes: Uint8Array, mime: string): void {
  const url = URL.createObjectURL(new Blob([bytes as unknown as BlobPart], { type: mime }))
  const anchor = document.createElement('a')
  anchor.href = url
  anchor.download = name
  anchor.click()
  setTimeout(() => URL.revokeObjectURL(url), 10_000)
}

function toBytes(data: ArrayBuffer | Uint8Array): Uint8Array {
  return data instanceof Uint8Array ? data : new Uint8Array(data)
}

async function saveDocument(path: string, data: ArrayBuffer | Uint8Array): Promise<{ ok: boolean; error?: string }> {
  const id = parseDocumentVirtualPath(path)
  if (!id) return { ok: false, error: 'not-saved' }
  const bytes = toBytes(data)
  const ifMatch = state.versions.get(path) ?? (await state.client.get(id)).version
  try {
    const meta = await state.client.update({ id, bytes, ifMatch })
    remember(meta, path)
    return { ok: true }
  } catch (error) {
    const conflict = error as { code?: string; currentVersion?: number }
    if (conflict.code === 'version_conflict' && typeof conflict.currentVersion === 'number') {
      // another writer won: adopt the head so the next save lands
      state.versions.set(path, conflict.currentVersion)
      return { ok: false, error: 'version-conflict' }
    }
    return { ok: false, error: (error as Error).message }
  }
}

const noop = (): void => {}
const asyncNull = async (): Promise<null> => null
const noSubscribers = (): (() => void) => () => {}

const impl: Record<string, unknown> = {
  // ---- app chrome ----
  getLanguage: async () => 'zh',
  getSystemLocale: async () => navigator.language,
  onLanguageChanged: noSubscribers,
  getTheme: async () => 'system',
  onThemeChanged: noSubscribers,
  getDocumentTheme: async () => 'follow',
  onDocumentThemeChanged: noSubscribers,
  getMeasurementUnit: async () => 'cm',
  setMeasurementUnit: async (unit: string) => unit,
  onMeasurementUnitChanged: noSubscribers,
  getAutoSaveDefault: async () => ({ on: false, updatedAt: 0 }),
  onAutoSaveDefaultChanged: noSubscribers,
  getAuthorName: async () => state.context?.userId ?? 'guest',
  onAuthorNameChanged: noSubscribers,
  getAiPanelPrefs: asyncNull,
  setAiPanelPrefs: asyncNull,
  onAiPanelPrefsChanged: noSubscribers,
  onChromePressed: noSubscribers,

  // ---- documents ----
  openDocx: async () => openDocument(),
  openDocxPath: async (path: string) => openDocument(parseDocumentVirtualPath(path)),
  consumePendingOpenDocx: async () => {
    const id = new URLSearchParams(location.search).get('doc')
    return openDocument(id)
  },
  consumeNewBlankDoc: asyncNull,
  consumeAiDocContent: asyncNull,
  consumeHeadlessExport: asyncNull,
  getRecentFiles: async () => {
    const page = await state.client.list({ limit: 20 })
    return page.documents.map((doc) => virtualPath(doc))
  },
  saveDocx: async (path: string, data: ArrayBuffer) => saveDocument(path, data),
  saveDocxAs: async (defaultName: string, data: ArrayBuffer) => {
    download(defaultName, toBytes(data), 'application/octet-stream')
    return { ok: true, path: defaultName }
  },
  saveDocxNew: async (defaultName: string, data: ArrayBuffer) => {
    const meta = await state.client.create({
      name: defaultName,
      mime: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      bytes: toBytes(data),
    })
    return { ok: true, path: remember(meta) }
  },
  saveDocxTo: async (path: string, data: ArrayBuffer) => saveDocument(path, data),
  renameDoc: async (name: string) => {
    const id = state.activePath ? parseDocumentVirtualPath(state.activePath) : null
    if (!id) return { ok: false, error: 'missing' as const }
    const renamed = await fetch(`/api/documents/${encodeURIComponent(id)}`, {
      method: 'PATCH',
      credentials: 'include',
      headers: { 'content-type': 'application/json', 'x-genoffice-csrf': csrfToken() },
      body: JSON.stringify({ name }),
    })
    if (!renamed.ok) return { ok: false, error: 'failed' as const }
    const body = (await renamed.json()) as { document: DocumentMeta }
    const path = remember(body.document)
    return { ok: true as const, path }
  },
  fileInfo: async (): Promise<DocFileInfo | null> => {
    const path = state.activePath
    if (!path) return null
    const id = parseDocumentVirtualPath(path)
    if (!id) return null
    const meta = state.metas.get(path) ?? (await state.client.get(id))
    return {
      path,
      sizeBytes: meta.sizeBytes,
      createdMs: Date.parse(meta.createdAt),
      modifiedMs: Date.parse(meta.updatedAt),
    }
  },
  createDocument: asyncNull,
  confirmDocumentReplace: async () => true,
  writeRecoveryCopy: async () => ({ ok: true }),

  // ---- spelling: the browser has no dictionary, so nothing is flagged ----
  spellIsMisspelled: () => false,
  spellAreMisspelled: (words: string[]) => words.map(() => false),
  spellSuggestions: () => [],
  spellLanguages: async () => ({ active: ['en'], available: ['en'] }),
  spellSetLanguages: async () => ({ active: ['en'], available: ['en'] }),
  spellAddWord: async () => true,
  spellIgnoreWord: async () => true,
  spellResetIgnored: asyncNull,
  spellReplace: asyncNull,
  onSpellDictionaryReady: noSubscribers,

  // ---- keyboard / context menu ----
  getKeyOverrides: async () => ({}),
  setKeyOverrides: async () => ({}),
  onKeyOverridesChanged: noSubscribers,
  keyCatalog: async () => [],
  setDocumentKeyOverrides: noop,
  armContextMenu: noop,
  claimContextMenu: noop,
  onContextMenuRequest: noSubscribers,
  reportCommandState: noop,

  // ---- AI: no provider is configured for the web build ----
  getAiSettings: async () => null,
  setAiSettings: async () => null,
  onAiSettingsChanged: noSubscribers,
  aiChat: async () => {
    throw new Error('ai-unavailable')
  },
  aiStream: async (request: { requestId: string }) => {
    emit('ai:stream-chunk', {
      requestId: request.requestId,
      type: 'error',
      error: 'AI is not configured for the web build',
      errorCode: 'network',
    })
    emit('ai:stream-chunk', { requestId: request.requestId, type: 'done' })
    return { ok: false }
  },
  aiStreamCancel: asyncNull,
  onAiStream: (handler: (chunk: unknown) => void) => on('ai:stream-chunk', handler),
  skillsList: async () => [],
  skillText: asyncNull,
  webSearch: async () => [],
  imageSearch: async () => [],
  getGskStatus: asyncNull,
  aiGskStatus: asyncNull,
  onGskLoginLanded: noSubscribers,

  // ---- printing / export ----
  print: async () => window.print(),
  listPrinters: async () => [],
  exportHtml: async (defaultName: string, html: string) => {
    download(defaultName.endsWith('.html') ? defaultName : `${defaultName}.html`, new TextEncoder().encode(html), 'text/html')
    return { ok: true }
  },
  exportMarkdown: async (defaultName: string, markdown: string) => {
    download(
      defaultName.endsWith('.md') ? defaultName : `${defaultName}.md`,
      new TextEncoder().encode(markdown),
      'text/markdown',
    )
    return { ok: true }
  },
  getPathForFile: () => '',
  openNewTab: noop,
  openSourcePath: noop,
  listDocsTabs: async () => [],
  onDetachedWindowsChanged: noSubscribers,
  detachedWindowCount: async () => 1,
  onMenuCommand: noSubscribers,
  onPastePlain: noSubscribers,
  onCloseCheck: noSubscribers,
  onCloseSaveRequest: noSubscribers,
  reportCloseCheck: noop,
  reportCloseSaveResult: noop,
  onRenamedDocx: noSubscribers,
  onOpenDocx: noSubscribers,
  onViewImage: noSubscribers,
  onLinkSourceMark: noSubscribers,
  onTeardown: noSubscribers,
  onMcpCommand: noSubscribers,
  onZoteroRequest: noSubscribers,
  onCloseSaveRequestResult: noop,
  fontMetrics: asyncNull,
  fontAliases: async () => ({}),
}

function csrfToken(): string {
  const match = /(?:^|;\s*)genoffice_csrf=([^;]+)/.exec(document.cookie)
  return match ? decodeURIComponent(match[1] as string) : ''
}

/** Unknown members answer with a neutral value instead of throwing mid-render. */
function fallback(name: string): unknown {
  if (name === 'then') return undefined
  if (/^on[A-Z]/.test(name)) return noSubscribers
  return asyncNull
}

export function installWebHost(): void {
  const desktop = new Proxy(impl, {
    get(target, property, receiver) {
      if (typeof property === 'symbol') return Reflect.get(target, property, receiver)
      if (property in target) return Reflect.get(target, property, receiver)
      return fallback(property)
    },
    has: () => true,
  }) as unknown as DesktopApi

  ;(window as unknown as { desktop: DesktopApi }).desktop = desktop
  ;(window as unknown as { aiNamingApi: unknown }).aiNamingApi = {
    suggestFileName: async (input: { content: string }) => input.content.slice(0, 40) || 'document',
  }
  ;(window as unknown as { projectApi: unknown }).projectApi = {
    resolveChat: async () => null,
    appendChat: async () => null,
    loadChat: async () => null,
    rebindChat: async () => null,
    listChats: async () => [],
    deleteChat: async () => null,
  }
}

export async function loadSession(): Promise<RequestContext | null> {
  const response = await fetch('/api/me', { credentials: 'include' })
  if (!response.ok) return null
  const body = (await response.json()) as { context?: RequestContext }
  state.context = body.context ?? null
  return state.context
}

/** OIDC builds bounce to the provider; dev builds land straight in the editor. */
export async function requireSession(): Promise<boolean> {
  const config = (await fetch('/api/auth/config', { credentials: 'include' }).then((response) =>
    response.json(),
  )) as { mode?: string; loginUrl?: string | null }
  if (config.mode === 'oidc') {
    const me = await fetch('/api/me', { credentials: 'include' })
    if (me.status === 401) {
      const returnTo = `${location.pathname}${location.search}`
      location.assign(`${config.loginUrl ?? '/api/auth/oidc/authorize'}?returnTo=${encodeURIComponent(returnTo)}`)
      return false
    }
  }
  await loadSession()
  return true
}
