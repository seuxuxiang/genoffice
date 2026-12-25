/**
 * Web implementation of the docs preload API.
 *
 * The renderer still talks to `window.desktop`; this module fills it with
 * HTTP-backed implementations. Only the boot path and manual save are real for
 * now — the rest resolve safely so the editor can render outside Electron.
 */
import { defaultAiSettings } from '@genoffice/ai-provider/browser'
import {
  documentVirtualPath,
  parseDocumentVirtualPath,
  type DocumentMeta,
} from '@genoffice/host-contract'
import { createDocumentClient, DocumentConflictError } from '@genoffice/host-bridge'
import { DEFAULT_AI_PANEL_PREFS } from '@genoffice/ui/ai-panel-prefs'
import type { DesktopApi, OpenDocxResult } from '../shared/ipc'

const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'

function toOpenResult(document: DocumentMeta): NonNullable<OpenDocxResult> {
  return {
    path: documentVirtualPath(document.id, document.name),
    name: document.name,
    dataUrl: `/api/documents/${document.id}/content`,
    hash: document.sha256,
  }
}

function pickFile(accept: string): Promise<File | null> {
  return new Promise((resolve) => {
    const input = document.createElement('input')
    input.type = 'file'
    input.accept = accept
    input.style.display = 'none'
    input.addEventListener(
      'change',
      () => {
        resolve(input.files?.[0] ?? null)
        input.remove()
      },
      { once: true },
    )
    document.body.append(input)
    input.click()
  })
}

export function installWebDesktop(): void {
  const documents = createDocumentClient()
  /** version this tab last read, per document; drives If-Match on save */
  const versions = new Map<string, number>()

  async function openById(id: string): Promise<OpenDocxResult> {
    const document = await documents.get(id).catch(() => null)
    if (!document) return null
    versions.set(document.id, document.version)
    return toOpenResult(document)
  }

  const api: Partial<DesktopApi> = {
    getLanguage: async () => 'zh',
    getSystemLocale: async () => 'zh-CN',
    getTheme: async () => 'system',
    onThemeChanged: () => () => {},
    getDocumentTheme: async () => 'follow',
    onDocumentThemeChanged: () => () => {},
    getMeasurementUnit: async () => ({ unit: 'cm', explicit: false }),
    setMeasurementUnit: async () => ({ unit: 'cm', explicit: true }),
    onMeasurementUnitChanged: () => () => {},
    getAutoSaveDefault: async () => ({ on: false, updatedAt: 0 }),
    onAutoSaveDefaultChanged: () => () => {},
    getAuthorName: async () => '',
    onAuthorNameChanged: () => () => {},
    getAiPanelPrefs: async () => DEFAULT_AI_PANEL_PREFS,
    setAiPanelPrefs: async (patch) => ({ ...DEFAULT_AI_PANEL_PREFS, ...patch }),
    onAiPanelPrefsChanged: () => () => {},
    getAiSettings: async () => defaultAiSettings(),
    setAiSettings: async () => {},
    onAiSettingsChanged: () => () => {},
    getRecentFiles: async () => {
      const page = await documents.list({ limit: 20 }).catch(() => null)
      return page?.documents.map((document) => documentVirtualPath(document.id, document.name)) ?? []
    },
    getKeyOverrides: async () => ({}),
    onKeyOverridesChanged: () => () => {},

    confirmDocumentReplace: async () => true,
    consumeNewBlankDoc: async () => true,
    consumeAiDocContent: async () => null,
    consumeHeadlessExport: async () => null,
    consumePendingOpenDocx: async () => {
      const id = new URLSearchParams(window.location.search).get('doc')
      if (id) {
        const pending = await openById(id)
        if (pending) return pending
      }
      const page = await documents.list({ limit: 1 }).catch(() => null)
      const first = page?.documents[0]
      return first ? toOpenResult(first) : null
    },
    onOpenDocx: () => () => {},
    onRenamedDocx: () => () => {},
    openDocxPath: async (path: string) => {
      const id = parseDocumentVirtualPath(path)
      return id ? openById(id) : null
    },
    openDocx: async () => {
      const file = await pickFile('.docx')
      if (!file) return null
      const document = await documents.create({
        name: file.name,
        mime: DOCX_MIME,
        bytes: await file.arrayBuffer(),
      })
      versions.set(document.id, document.version)
      return toOpenResult(document)
    },

    saveDocx: async (path: string, data: ArrayBuffer) => {
      const id = parseDocumentVirtualPath(path)
      if (!id) return { ok: false, error: 'invalid document path' }
      try {
        const updated = await documents.update({
          id,
          bytes: data,
          ifMatch: versions.get(id) ?? 1,
          mime: DOCX_MIME,
        })
        versions.set(id, updated.version)
        return { ok: true }
      } catch (err) {
        if (err instanceof DocumentConflictError) return { ok: false, reason: 'external-modified' }
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
    writeRecoveryCopy: async () => ({ ok: true }),
    saveDocxNew: async (defaultName: string, data: ArrayBuffer) => {
      const document = await documents.create({
        name: defaultName || 'Untitled.docx',
        mime: DOCX_MIME,
        bytes: data,
      })
      versions.set(document.id, document.version)
      return { ok: true, path: documentVirtualPath(document.id, document.name) }
    },
    saveDocxAs: async (defaultName: string, data: ArrayBuffer) => {
      const document = await documents.create({
        name: defaultName || 'Untitled.docx',
        mime: DOCX_MIME,
        bytes: data,
      })
      versions.set(document.id, document.version)
      return { ok: true, path: documentVirtualPath(document.id, document.name) }
    },
    saveDocxTo: async () => ({
      ok: false,
      error: 'Saving to an explicit path is not available in the web build',
    }),
    getPathForFile: () => '',
    fontAliases: async () => ({}),
    spellIsMisspelled: () => false,
    spellAreMisspelled: (words: string[]) => words.map(() => false),
    spellSuggestions: () => [],
    spellLanguages: async () => ({ active: ['en-US'], available: ['en-US'] }),
    spellSetLanguages: async () => ({ active: ['en-US'], available: ['en-US'] }),
    spellAddWord: async () => true,
    spellIgnoreWord: async () => true,
    spellResetIgnored: async () => {},
    spellReplace: async () => {},
    onSpellDictionaryReady: () => () => {},
  }

  const fallback = (property: string): unknown => {
    if (property.startsWith('on')) return () => () => {}
    // The editor calls many shell-only methods on user actions. Returning a
    // resolved null keeps those paths inert instead of crashing the page.
    return async () => null
  }

  window.desktop = new Proxy(api as Record<PropertyKey, unknown>, {
    get(target, property, receiver) {
      if (Reflect.has(target, property)) return Reflect.get(target, property, receiver)
      return typeof property === 'string' ? fallback(property) : undefined
    },
  }) as unknown as DesktopApi
}
