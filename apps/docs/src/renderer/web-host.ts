import { normalizeLang, type Lang } from '@genoffice/i18n'
import { defaultAiSettings } from '@genoffice/ai-provider/browser'
import { DEFAULT_AI_PANEL_PREFS } from '@genoffice/ui'
import {
  documentVirtualPath,
  parseDocumentVirtualPath,
  sanitizeDocumentName,
  type DocumentMeta,
  type HostSession,
} from '@genoffice/host-contract'
import {
  bootDocument,
  bytesUrl,
  createDocumentClient,
  createWebHost,
  DocumentConflictError,
  installWebHost,
  pickFile,
  requireSession,
  WebDocumentSession,
} from '@genoffice/host-bridge'
import type {
  DesktopApi,
  OpenFileResult,
  PickImageResult,
  PickDocxResult,
} from '../shared/ipc'

const DOCX_ACCEPT = '.docx,.dotx,application/vnd.openxmlformats-officedocument.wordprocessingml.document'
const IMAGE_ACCEPT = 'image/png,image/jpeg,image/gif'

const client = createDocumentClient()

function ensureDocxName(name: string): string {
  const clean = sanitizeDocumentName(name)
  return /\.docx$/i.test(clean) ? clean : `${clean.replace(/\.[^.]+$/, '')}.docx`
}

class DocsWebHost {
  private doc: WebDocumentSession | null = null
  private started = false

  constructor(
    private readonly session: HostSession,
    private readonly language: Lang,
  ) {}

  async start(): Promise<void> {
    if (this.started) return
    this.started = true
    this.doc = await bootDocument(client, 'docs')
  }

  private async resultOf(doc: WebDocumentSession): Promise<OpenFileResult> {
    const bytes = await doc.read()
    return {
      path: doc.path,
      name: doc.name,
      dataUrl: bytesUrl(bytes, doc.info.mime),
      hash: `v${doc.version}`,
    }
  }

  private async adopt(meta: DocumentMeta, bytes?: Uint8Array): Promise<WebDocumentSession> {
    this.doc = new WebDocumentSession(client, meta, bytes ?? null)
    return this.doc
  }

  private async pickAndCreate(): Promise<OpenFileResult | null> {
    const [file] = await pickFile(DOCX_ACCEPT)
    if (!file) return null
    const bytes = new Uint8Array(await file.arrayBuffer())
    const meta = await client.create({
      name: ensureDocxName(file.name),
      appId: 'docs',
      data: file,
      mime: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    })
    return this.resultOf(await this.adopt(meta, bytes))
  }

  /** The methods that actually do something in a browser; the proxy answers the rest. */
  build(): DesktopApi {
    const overrides: Record<string, unknown> = {
      // ---- appearance / settings ----
      getLanguage: async () => this.language,
      getSystemLocale: async () => navigator.language,
      onLanguageChanged: () => () => {},
      getTheme: async () => 'system',
      onThemeChanged: () => () => {},
      getDocumentTheme: async () => 'follow',
      onDocumentThemeChanged: () => () => {},
      getMeasurementUnit: async () => 'cm',
      setMeasurementUnit: async () => undefined,
      onMeasurementUnitChanged: () => () => {},
      getAutoSaveDefault: async () => ({ on: true, updatedAt: 0 }),
      onAutoSaveDefaultChanged: () => () => {},
      getAuthorName: async () => this.session.displayName,
      onAuthorNameChanged: () => () => {},
      getAiPanelPrefs: async () => DEFAULT_AI_PANEL_PREFS,
      setAiPanelPrefs: async () => undefined,
      onAiPanelPrefsChanged: () => () => {},
      getAiSettings: async () => defaultAiSettings(),
      setAiSettings: async () => undefined,
      onAiSettingsChanged: () => () => {},
      openAiModelSettings: async () => undefined,
      openSkillsSettings: async () => undefined,

      // ---- keys / context menu ----
      keyCatalog: async () => [],
      getKeyOverrides: async () => ({}),
      setKeyOverrides: async () => undefined,
      onKeyOverridesChanged: () => () => {},
      setDocumentKeyOverrides: () => undefined,
      armContextMenu: () => undefined,
      claimContextMenu: () => undefined,

      // ---- spelling: no system checker in a page ----
      spellAddWord: async () => false,
      spellIgnoreWord: async () => false,
      spellResetIgnored: async () => undefined,
      spellReplace: async () => undefined,
      spellIsMisspelled: () => false,
      spellSuggestions: () => [],
      spellLanguages: async () => ({ active: [], available: [] }),
      spellSetLanguages: async () => ({ active: [], available: [] }),
      onSpellDictionaryReady: () => () => {},

      // ---- documents ----
      consumePendingOpenDocx: async () => {
        await this.start()
        return this.doc ? this.resultOf(this.doc) : null
      },
      openDocx: async () => this.pickAndCreate(),
      openDocxPath: async (path: string) => {
        const parsed = parseDocumentVirtualPath(path)
        if (!parsed) return null
        const meta = await client.get(parsed.id)
        return this.resultOf(await this.adopt(meta))
      },
      saveDocx: async (path: string, data: ArrayBuffer, auto?: boolean) => {
        try {
          const target = await this.docForPath(path)
          await target.save(new Uint8Array(data), target.info.mime)
          return { ok: true }
        } catch (error) {
          if (error instanceof DocumentConflictError) {
            return auto
              ? { ok: false, reason: 'external-modified' }
              : { ok: false, error: '文档已被其他窗口修改，请刷新页面后重试' }
          }
          return { ok: false, error: error instanceof Error ? error.message : String(error) }
        }
      },
      saveDocxAs: async (defaultName: string, data: ArrayBuffer) => this.saveAs(defaultName, data),
      saveDocxNew: async (defaultName: string, data: ArrayBuffer) => this.saveAs(defaultName, data),
      renameDoc: async (name: string) => {
        if (!this.doc) return { ok: false, error: 'missing' }
        try {
          await this.doc.rename(ensureDocxName(name))
          return { ok: true, path: this.doc.path }
        } catch (error) {
          return { ok: false, error: error instanceof Error ? error.message : 'failed' }
        }
      },
      moveDoc: async () => null,
      fileInfo: async () => {
        if (!this.doc) return null
        const info = this.doc.info
        return {
          path: this.doc.path,
          sizeBytes: info.sizeBytes,
          createdMs: info.createdAt,
          modifiedMs: info.updatedAt,
        }
      },
      getRecentFiles: async () => {
        const page = await client.list({ app: 'docs', limit: 10 })
        return page.items.map((item) => documentVirtualPath(item.id, item.name))
      },
      createDocument: async () => ({
        ok: false,
        error: '网页版暂不支持由 AI 直接新建文档，请先在门户上传或新建。',
      }),
      openResultTab: async () => undefined,

      // ---- pickers that browsers can satisfy ----
      pickImage: async () => this.pickImage(),
      pickDocx: async () => this.pickDocx(),
      pickLinkFile: async () => null,
      readLinkSource: async () => ({ ok: false, reason: 'missing' }),
      openLinkSource: async () => false,
      organizerOpen: async () => null,
      organizerSave: async () => ({ ok: false, error: '网页版不支持' }),
      pickMergeDataSource: async () => null,
      writeMergeOutput: async () => ({ ok: false, error: '网页版不支持' }),

      // ---- printing / export: no native pipeline in a page ----
      listPrinters: async () => [],
      print: async () => ({ ok: false, error: '网页版请使用浏览器打印（Ctrl/⌘+P）' }),
      exportPdf: async () => ({ ok: false, error: '网页版请使用浏览器打印为 PDF' }),
      printPdfBuffer: async () => ({ ok: false, error: '网页版不支持' }),
      exportHtml: async () => ({ ok: false, error: '网页版不支持' }),
      exportMarkdown: async () => ({ ok: false, error: '网页版不支持' }),
      captureWindow: async () => null,

      // ---- lists / templates / themes ----
      listTemplates: async () => [],
      listThemes: async () => [],
      saveTheme: async () => ({ ok: false, error: '网页版不支持' }),
      deleteTheme: async () => false,
      pickTheme: async () => null,
      saveTemplate: async () => ({ ok: false, error: '网页版不支持' }),
      openTemplate: async () => null,
      openTemplateDecrypt: async () => ({ ok: false, reason: 'unsupported' }),

      // ---- tabs / windows ----
      listDocsTabs: async () => [],
      openNewTab: async (openPath?: string | null) => {
        const parsed = openPath ? parseDocumentVirtualPath(openPath) : null
        if (parsed) window.open(`/docs/?doc=${encodeURIComponent(parsed.id)}`, '_blank')
        return undefined
      },
      detachedWindowCount: async () => 0,
      arrangeAllWindows: async () => undefined,
      gatherWindows: async () => undefined,
      focusDocsTab: async () => undefined,

      // ---- Zotero / knowledge base / MCP ----
      zoteroAvailable: async () => false,
      zoteroCommand: async () => null,
      zoteroSearch: async () => [],
      zoteroCollections: async () => [],
      zoteroCollectionItems: async () => [],
      zoteroCiteData: async () => null,
      kbList: async () => [],
      kbSearch: async () => [],
      kbRead: async () => '',
      signalMcpReady: () => undefined,
      reportMcpResult: () => undefined,

      // ---- attachments ----
      pickAttachments: async () => [],
      addAttachmentPaths: async () => [],
      readAttachment: async () => '',
      readAttachmentImage: async () => null,
      fetchImage: async () => null,

      // ---- AI: shows an inline "not configured" message instead of hanging ----
      aiChat: async () => ({ error: '网页版未配置 AI 服务' }),
      aiStream: async () => ({ error: '网页版未配置 AI 服务' }),
      aiStreamCancel: async () => undefined,
      aiGskStatus: async () => ({ signedIn: false }),
      aiGskLogin: async () => ({ ok: false }),
      skillsList: async () => [],
      skillText: async () => '',
      runCli: async () => ({ ok: false, error: '网页版不支持本地 CLI' }),
      webSearch: async () => ({ results: [] }),
      imageSearch: async () => ({ results: [] }),
      analyzeMedia: async () => ({ error: '网页版不支持' }),
      aiGenerateImage: async () => ({ error: '网页版不支持' }),
      copyImageToClipboard: async () => false,

      // ---- filesystem stand-ins ----
      getPathForFile: (file: File) => `upload://${file.name}`,
    }

    return createWebHost<DesktopApi>(overrides, {
      values: {
        onOpenDocx: () => () => {},
        onRenamedDocx: () => () => {},
        onTeardown: () => () => {},
        onChromePressed: () => () => {},
        onContextMenuRequest: () => () => {},
        onMenuCommand: () => () => {},
        onCloseCheck: () => () => {},
        onCloseSaveRequest: () => () => {},
        onViewImage: () => () => {},
        onMcpCommand: () => () => {},
        onAiStream: () => () => {},
        onZoteroRequest: () => () => {},
        onLinkSourceMark: () => () => {},
        onGskLoginLanded: () => () => {},
        onDetachedWindowsChanged: () => () => {},
        onPastePlain: () => () => {},
        reportCommandState: () => undefined,
        reportCloseCheck: () => undefined,
        reportCloseSaveResult: () => undefined,
        respondToZotero: () => undefined,
        offerLinkSource: () => undefined,
        linkSourceMarked: () => undefined,
        consumeNewBlankDoc: async () => false,
        consumeAiDocContent: async () => null,
        consumeHeadlessExport: async () => null,
        headlessExportDone: () => undefined,
        confirmDocumentReplace: async () => false,
        docPasswordIntentRevision: async () => 0,
        discardDocPasswordIntents: async () => undefined,
        fontMetrics: async () => null,
        fontAliases: async () => ({}),
        setDocPassword: async () => ({ ok: false, error: '网页版不支持加密' }),
        openDocxDecrypt: async () => null,
        convertAltChunkHtml: async () => '',
        writeRecoveryCopy: async () => ({ ok: false }),
        saveImageAs: async () => false,
        pickExportImagesTarget: async () => null,
        takeExportPdf: async () => null,
        writeExportImage: async () => false,
        saveMergedPdf: async () => ({ ok: false, error: '网页版不支持' }),
        collectPrintGarbage: async () => undefined,
      },
      defaults: { get: { getRecentFiles: [], listPrinters: [] }, flag: false },
    })
  }

  private async docForPath(path: string): Promise<WebDocumentSession> {
    if (this.doc && this.doc.path === path) return this.doc
    const parsed = parseDocumentVirtualPath(path)
    if (!parsed) throw new Error(`无法识别的文档路径：${path}`)
    const meta = await client.get(parsed.id)
    return this.adopt(meta)
  }

  private async saveAs(defaultName: string, data: ArrayBuffer) {
    const name = ensureDocxName(defaultName)
    const meta = await client.create({
      name,
      appId: 'docs',
      data: new Uint8Array(data),
      mime: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    })
    const doc = await this.adopt(meta, new Uint8Array(data))
    return { ok: true, path: doc.path }
  }

  private async pickImage(): Promise<PickImageResult | null> {
    const [file] = await pickFile(IMAGE_ACCEPT)
    if (!file) return null
    const bytes = new Uint8Array(await file.arrayBuffer())
    let binary = ''
    for (const byte of bytes) binary += String.fromCharCode(byte)
    const base64 = btoa(binary)
    const mime = (file.type || 'image/png') as PickImageResult['mime']
    return {
      base64,
      mime,
      name: file.name,
      path: `upload://${encodeURIComponent(file.name)}`,
      url: `data:${mime};base64,${base64}`,
    }
  }

  private async pickDocx(): Promise<PickDocxResult> {
    const [file] = await pickFile(DOCX_ACCEPT)
    if (!file) return null
    const bytes = new Uint8Array(await file.arrayBuffer())
    return {
      name: file.name,
      path: `upload://${encodeURIComponent(file.name)}`,
      dataUrl: bytesUrl(bytes, 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'),
    }
  }
}

/**
 * Install the browser `window.desktop` for Docs: real document I/O through the
 * API, static preferences, and graceful "unavailable" answers for everything
 * that needs a desktop process.
 */
export async function installDocsWebHost(): Promise<{ session: HostSession }> {
  const session = await requireSession()
  const language = normalizeLang(navigator.language)
  const host = new DocsWebHost(session, language)
  installWebHost('desktop', host.build())
  installWebHost(
    'projectApi',
    createWebHost({}, { values: { listChats: [], loadChat: [] } }),
  )
  installWebHost(
    'aiNamingApi',
    createWebHost({}, {
      values: { suggestFileName: async () => ({ ok: false, error: '网页版未配置 AI 服务' }) },
    }),
  )
  return { session }
}
