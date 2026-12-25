import { normalizeLang, type Lang } from '@genoffice/i18n'
import { defaultAiSettings } from '@genoffice/ai-provider/browser'
import { DEFAULT_AI_PANEL_PREFS } from '@genoffice/ui'
import {
  parseDocumentVirtualPath,
  sanitizeDocumentName,
  type HostSession,
} from '@genoffice/host-contract'
import {
  bootDocument,
  createDocumentClient,
  createWebHost,
  DocumentConflictError,
  installWebHost,
  requireSession,
  WebDocumentSession,
} from '@genoffice/host-bridge'
import type { MarkdownApi, SaveMarkdownRequest, SaveMarkdownResult } from '../shared/ipc'
import { normalizeMarkdownTheme, type MarkdownTheme } from '../shared/markdown-theme'
import { normalizeMarkdownPageSize, type MarkdownPageSize } from '../shared/markdown-page'

const MARKDOWN_MIME = 'text/markdown; charset=utf-8'
const UNTITLED = 'untitled.md'

const client = createDocumentClient()

function ensureMarkdownName(name: string): string {
  const clean = sanitizeDocumentName(name || UNTITLED)
  return /\.(md|markdown|mdx)$/i.test(clean) ? clean : `${clean.replace(/\.[^.]+$/, '')}.md`
}

/**
 * The browser stand-in for `window.markdownApi`.
 *
 * The editor keeps speaking paths: `consumePending()` hands it the virtual path
 * of the server document (`genoffice-doc://<id>/<name>`), `readFile` fetches the
 * text and `save` PUTs it back against the version this tab opened. Everything
 * that needs a desktop process (a native picker, an asset folder, the vault
 * walk, PDF/DOCX export) answers with the shape its caller expects but does no
 * work, so the editor boots and edits instead of failing on the first call.
 */
class MarkdownWebHost {
  private doc: WebDocumentSession | null = null
  private started = false
  private theme: MarkdownTheme = 'default'
  private pageSize: MarkdownPageSize = 'auto'

  constructor(
    private readonly session: HostSession,
    private readonly language: Lang,
  ) {}

  /** The document this tab owns: `?doc=<id>`, else the newest markdown document. */
  private async start(): Promise<WebDocumentSession | null> {
    if (!this.started) {
      this.started = true
      this.doc = await bootDocument(client, 'markdown')
    }
    return this.doc
  }

  /** Save As: a copy of the buffer under a new server document (the old one stays). */
  private async createFrom(request: SaveMarkdownRequest): Promise<SaveMarkdownResult> {
    const name = ensureMarkdownName(request.defaultName ?? request.suggestedName ?? UNTITLED)
    const meta = await client.create({
      name,
      appId: 'markdown',
      data: request.text,
      mime: MARKDOWN_MIME,
    })
    this.doc = new WebDocumentSession(client, meta, new TextEncoder().encode(request.text))
    return { ok: true, path: this.doc.path, writtenText: request.text }
  }

  private async save(request: SaveMarkdownRequest): Promise<SaveMarkdownResult> {
    // an untitled note (or an explicit Save As) becomes a new server document
    if (request.mode === 'saveAs' || !(await this.start())) return this.createFrom(request)
    const target = this.doc!
    try {
      // the reader chose "overwrite" over the newer server copy: adopt its version first
      if (request.overwrite) target.adopt(await client.get(target.id))
      await target.save(request.text, MARKDOWN_MIME)
      return { ok: true, path: target.path, writtenText: request.text }
    } catch (error) {
      if (error instanceof DocumentConflictError) {
        return { ok: false, error: '文档已被其他窗口修改，请刷新页面后重试', conflict: true }
      }
      return { ok: false, error: error instanceof Error ? error.message : String(error) }
    }
  }

  build(): MarkdownApi {
    return createWebHost<MarkdownApi>(
      {
        // ---- documents ----
        consumePending: async () => {
          const doc = await this.start()
          return doc ? doc.path : null
        },
        readFile: async (path: string) => {
          const parsed = parseDocumentVirtualPath(path)
          if (!parsed) throw new Error(`无法识别的文档路径：${path}`)
          if (!this.doc || this.doc.id !== parsed.id) {
            this.doc = new WebDocumentSession(client, await client.get(parsed.id))
          }
          return client.readText(parsed.id)
        },
        save: async (request: SaveMarkdownRequest) => this.save(request),
        openSourcePath: async (path: string) => {
          const parsed = parseDocumentVirtualPath(path)
          if (!parsed) return 'missing' as const
          window.open(`/markdown/?doc=${encodeURIComponent(parsed.id)}`, '_blank')
          return undefined
        },

        // ---- shell menu and window plumbing: no main process to talk to ----
        setDirty: () => undefined,
        sendSaveRequestAck: () => undefined,
        sendReadTextResult: () => undefined,
        sendCloseSaveResult: () => undefined,
        ackFileChangedOnDisk: () => undefined,
        consumeHeadlessExport: async () => null,
        headlessExportDone: () => undefined,

        // ---- the vault: one document per tab, so there is no library to walk ----
        resolveWikiLinks: async () => ({}),
        rememberWikiFragment: async () => undefined,
        takeWikiFragment: async () => '',
        listWikiNotes: async () => [],
        createWikiNote: async () => ({ ok: false }),
        wikiHeads: async () => [],
        wikiBacklinks: async () => [],
        wikiTags: async () => [],
        wikiGraph: async () => ({ nodes: [], edges: [], truncated: false, totalNotes: 0 }),

        // ---- images: no assets directory next to the document ----
        pickImage: async () => null,
        saveImage: async () => null,
        readImage: async () => null,
        saveImageAs: async () => ({ ok: false, error: '网页版不支持保存图片到本地' }),
        getImageHost: async () => null,
        setImageHost: async () => null,
        uploadImage: async () => ({ ok: false, error: '网页版未配置图床' }),
        fetchImage: async () => null,

        // ---- appearance / settings ----
        getLanguage: async () => this.language,
        getTheme: async () => 'system',
        getDocumentTheme: async () => 'follow',
        getMarkdownTheme: async () => this.theme,
        setMarkdownTheme: async (theme: MarkdownTheme) => {
          this.theme = normalizeMarkdownTheme(theme)
          return this.theme
        },
        listUserThemes: async () => [],
        readUserTheme: async () => null,
        openUserThemesFolder: async () => false,
        getMarkdownPageSize: async () => this.pageSize,
        setMarkdownPageSize: async (size: MarkdownPageSize) => {
          this.pageSize = normalizeMarkdownPageSize(size)
          return this.pageSize
        },
        getAutoSaveDefault: async () => ({ on: true, updatedAt: 0 }),
        getAiPanelPrefs: async () => DEFAULT_AI_PANEL_PREFS,
        setAiPanelPrefs: async () => DEFAULT_AI_PANEL_PREFS,
        getAiSettings: async () => defaultAiSettings(),
        setAiSettings: async () => undefined,
        openAiModelSettings: async () => undefined,
        openSkillsSettings: async () => undefined,

        // ---- export / print: the browser's own pipeline is the answer ----
        exportPdf: async () => ({ ok: false, error: '网页版请使用浏览器打印为 PDF（Ctrl/⌘+P）' }),
        exportDocx: async () => ({ ok: false, error: '网页版不支持导出 DOCX' }),
        prepareImageExport: async () => ({ ok: false, error: '网页版不支持导出图片' }),
        writeExportImage: async () => ({ ok: false, error: '网页版不支持导出图片' }),
        finishImageExport: async () => ({ ok: false, error: '网页版不支持导出图片' }),

        // ---- AI: answers "not configured" instead of hanging ----
        aiStream: async () => undefined,
        aiStreamCancel: async () => undefined,
        aiGskStatus: async () => ({ loggedIn: false }),
        skillsList: async () => [],
        skillText: async () => '',
        webSearch: async () => ({ results: [], method: 'unavailable' }),
        imageSearch: async () => ({ images: [], method: 'unavailable' }),
        aiGenerateImage: async () => ({ error: '网页版未配置 AI 服务' }),
      },
      {
        // every `on*Changed` / `on*Request` subscription the proxy has to answer with an unsubscribe
        values: {
          onSaveRequest: () => () => {},
          onCloseSaveRequest: () => () => {},
          onReadTextRequest: () => () => {},
          onFileRenamed: () => () => {},
          onFileChangedOnDisk: () => () => {},
          onViewImage: () => () => {},
          onExportRequest: () => () => {},
          onPrintRequest: () => () => {},
          onNameWithAiRequest: () => () => {},
          onLanguageChanged: () => () => {},
          onThemeChanged: () => () => {},
          onDocumentThemeChanged: () => () => {},
          onAutoSaveDefaultChanged: () => () => {},
          onAiPanelPrefsChanged: () => () => {},
          onAiSettingsChanged: () => () => {},
          onChromePressed: () => () => {},
          onUserThemesChanged: () => () => {},
          onAiStream: () => () => {},
        },
      },
    )
  }
}

/**
 * Install the browser `window.markdownApi`: real text I/O through the document
 * API, static preferences, and shaped "unavailable" answers for the rest.
 */
export async function installMarkdownWebHost(): Promise<{ session: HostSession }> {
  const session = await requireSession()
  const host = new MarkdownWebHost(session, normalizeLang(navigator.language))
  installWebHost('markdownApi', host.build())
  installWebHost('projectApi', createWebHost({}, { values: { listChats: [], loadChat: [] } }))
  installWebHost(
    'aiNamingApi',
    createWebHost(
      {},
      { values: { suggestFileName: async () => ({ ok: false, error: '网页版未配置 AI 服务' }) } },
    ),
  )
  return { session }
}
