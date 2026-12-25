/**
 * The browser `window.pdfApi`: real document I/O over the document API, and
 * shape-correct answers for everything that needs the Electron main process
 * (pdfium content edits, printing, certificates, OCR, native dialogs).
 */
import type { AiStreamChunk, AiStreamRequest } from '@genoffice/ai-provider'
import { defaultAiSettings } from '@genoffice/ai-provider/browser'
import { normalizeLang, type Lang } from '@genoffice/i18n'
import { DEFAULT_AI_PANEL_PREFS } from '@genoffice/ui'
import { parseDocumentVirtualPath, type HostSession } from '@genoffice/host-contract'
import {
  bootDocument,
  createDocumentClient,
  createWebHost,
  DocumentConflictError,
  downloadBytes,
  installWebHost,
  requireSession,
  WebDocumentSession,
} from '@genoffice/host-bridge'
import type { PdfApi, SavePdfRequest, SavePdfResult, SavedSignature } from '../shared/ipc'

const PDF_MIME = 'application/pdf'
/** Stages of a save that rewrite the PDF (annotations, forms, pages, protection) */
const EDIT_STAGES: readonly (keyof SavePdfRequest)[] = [
  'markups',
  'annotDeletes',
  'drawings',
  'noteEdits',
  'formValues',
  'stamps',
  'textEdits',
  'textInserts',
  'imageEdits',
  'redactions',
  'staticFormFills',
  'formWidgetEdits',
  'formFields',
  'blankPages',
  'rotations',
  'deletedPages',
  'pageOrder',
  'metadata',
  'outline',
  'attachments',
]
const SIGNATURE_STORE_KEY = 'genoffice-pdf-signatures'
const SIGNATURE_STORE_CAP = 12

const UNSUPPORTED_SAVE_EDITS =
  '网页版不支持在浏览器端写入批注、表单或页面编辑，请在桌面版完成保存'
const UNSUPPORTED_PRINT = '网页版请使用浏览器打印（Ctrl/⌘+P）'

const client = createDocumentClient()

/** Whether the save asks for work only the desktop save pipeline (pdfium/pdf-lib) can do */
function needsDesktopPipeline(request: SavePdfRequest): boolean {
  if (request.targetPath !== undefined) return true
  if (request.encryption !== undefined || request.decryption !== undefined) return true
  if (request.protectionDirty === true) return true
  return EDIT_STAGES.some((key) => {
    const value = request[key]
    return Array.isArray(value) ? value.length > 0 : value !== undefined
  })
}

/** Markers written as literal ASCII inside a PDF's dictionaries */
function bytesContain(bytes: Uint8Array, marker: string): boolean {
  const needle = new TextEncoder().encode(marker)
  const last = bytes.length - needle.length
  outer: for (let at = 0; at <= last; at++) {
    for (let i = 0; i < needle.length; i++) {
      if (bytes[at + i] !== needle[i]) continue outer
    }
    return true
  }
  return false
}

function base64ToBytes(base64: string): Uint8Array {
  const binary = atob(base64)
  const out = new Uint8Array(binary.length)
  for (let i = 0; i < binary.length; i++) out[i] = binary.charCodeAt(i)
  return out
}

class PdfWebHost {
  private doc: WebDocumentSession | null = null
  private started = false
  private readonly aiListeners = new Set<(chunk: AiStreamChunk) => void>()

  constructor(
    private readonly session: HostSession,
    private readonly language: Lang,
  ) {}

  async start(): Promise<void> {
    if (this.started) return
    this.started = true
    this.doc = await bootDocument(client, 'pdf')
  }

  private async adopt(id: string): Promise<WebDocumentSession> {
    this.doc = new WebDocumentSession(client, await client.get(id))
    return this.doc
  }

  private async docForPath(path: string): Promise<WebDocumentSession> {
    if (this.doc && this.doc.path === path) return this.doc
    const parsed = parseDocumentVirtualPath(path)
    if (!parsed) throw new Error(`无法识别的文档路径：${path}`)
    return this.adopt(parsed.id)
  }

  private readSavedSignatures(): SavedSignature[] {
    try {
      const raw = localStorage.getItem(SIGNATURE_STORE_KEY)
      const parsed: unknown = raw ? JSON.parse(raw) : []
      return Array.isArray(parsed) ? (parsed as SavedSignature[]).slice(0, SIGNATURE_STORE_CAP) : []
    } catch {
      return []
    }
  }

  private writeSavedSignatures(list: SavedSignature[]): void {
    try {
      localStorage.setItem(SIGNATURE_STORE_KEY, JSON.stringify(list))
    } catch {
      /* private mode / quota: reuse is best-effort */
    }
  }

  /** The methods that actually do something in a browser; the rest answer "unsupported". */
  build(): PdfApi {
    const overrides: Partial<PdfApi> & Record<string, unknown> = {
      // ---- documents ----
      consumePending: async () => {
        await this.start()
        return this.doc ? this.doc.path : null
      },
      openSourcePath: async (path: string) => {
        const parsed = parseDocumentVirtualPath(path)
        if (!parsed || parsed.id === this.doc?.id) return
        const url = new URL(window.location.href)
        url.search = `?doc=${encodeURIComponent(parsed.id)}`
        window.location.assign(url.toString())
      },
      readFile: async (path: string) => {
        const doc = await this.docForPath(path)
        const bytes = await doc.read()
        return bytes.slice().buffer as ArrayBuffer
      },
      readFileChunk: async (path: string, start: number, end: number) => {
        const doc = await this.docForPath(path)
        const bytes = await doc.read()
        const size = bytes.byteLength
        const from = Math.min(Math.max(0, Math.floor(start)), size)
        const to = Math.min(Math.max(from, Math.floor(end)), size)
        // The reader treats mtimeMs as "this file has not been replaced": the
        // document version moves on every save, which is exactly that signal.
        return { data: bytes.slice(from, to), fileSize: size, mtimeMs: doc.version }
      },
      fileHasXfaMarker: async (path: string) => {
        const doc = await this.docForPath(path)
        return bytesContain(await doc.read(), '/XFA')
      },
      checkPdfPassword: async (path: string) => {
        const doc = await this.docForPath(path)
        const encrypted = bytesContain(await doc.read(), '/Encrypt')
        return encrypted
          ? { ok: false as const, reason: 'unsupported-encryption' }
          : { ok: false as const, reason: 'not-encrypted' }
      },
      decryptPdf: async () => ({ ok: false as const, reason: 'unsupported-encryption' }),
      save: async (request: SavePdfRequest): Promise<SavePdfResult> => {
        if (needsDesktopPipeline(request)) return { ok: false, error: UNSUPPORTED_SAVE_EDITS }
        try {
          const doc = await this.docForPath(request.path)
          await doc.save(await doc.read(), PDF_MIME)
          return { ok: true }
        } catch (error) {
          if (error instanceof DocumentConflictError) {
            return { ok: false, error: '文档已被其他窗口修改，请刷新页面后重试' }
          }
          return { ok: false, error: error instanceof Error ? error.message : String(error) }
        }
      },
      requestRedactionCopy: async () => false,
      autoRename: async () => ({ renamed: false }),
      isUntitled: async () => false,
      validateTextEdits: async () => [],
      listEditFonts: async () => [],
      listFontFamilies: async () => [],
      canDrawText: async () => false,
      listPageImages: async () => [],
      listStaticFormFills: async () => [],
      surveyPages: async () => null,
      collectGarbage: async () => undefined,
      snapshotFile: async () => ({ ok: false as const, error: '网页版不支持文档快照' }),
      restoreFile: async () => ({ ok: false as const, error: '网页版不支持文档快照' }),
      dropSnapshots: async () => undefined,

      // ---- attachments ----
      pickAttachmentFile: async () => ({ ok: false as const, reason: '网页版不支持嵌入附件' }),
      exportAttachment: async (_path: string, name: string, bytesBase64: string) => {
        downloadBytes(name, base64ToBytes(bytesBase64))
        return { ok: true as const, targetPath: name }
      },

      // ---- pages / images / OCR: the pdfium pipelines are desktop-only ----
      ocrPage: async () => null,
      pageImagePng: async () => null,
      pagePreviewPng: async () => null,
      savedStampPicture: async () => null,
      extractPages: async () => ({ ok: false as const, error: '网页版不支持提取页面' }),
      insertPdf: async () => ({ ok: false as const, error: '网页版不支持插入 PDF' }),
      insertBlankPage: async () => ({ ok: false as const, error: '网页版不支持插入空白页' }),
      splitPdf: async () => ({ ok: false as const, error: '网页版不支持拆分文档' }),
      mergePdf: async () => ({ ok: false as const, error: '网页版不支持合并文档' }),
      mergePages: async () => ({ ok: false as const, error: '网页版不支持页面合并' }),
      replacePages: async () => ({ ok: false as const, error: '网页版不支持替换页面' }),
      setPageSize: async () => ({ ok: false as const, error: '网页版不支持修改页面尺寸' }),
      splitPages: async () => ({ ok: false as const, error: '网页版不支持拆页' }),
      cropPages: async () => ({ ok: false as const, error: '网页版不支持裁剪页面' }),
      exportImages: async () => ({ ok: false as const, error: '网页版不支持导出图片' }),
      reduceFileSize: async () => ({ ok: false as const, reason: '网页版不支持压缩文件' }),
      convertOffice: async () => undefined,
      createDocument: async () => ({
        ok: false,
        error: '网页版暂不支持由 AI 新建文档，请先在门户上传或新建。',
      }),

      // ---- compare ----
      compareReadPdf: async () => ({ ok: false as const, reason: '网页版不支持文件对比' }),
      compareReadOpen: async () => ({ ok: false as const, reason: '网页版不支持文件对比' }),

      // ---- printing: hand the job to the browser's own print dialog ----
      print: async () => ({ ok: false, error: UNSUPPORTED_PRINT }),
      printFile: async () => ({ ok: false, error: UNSUPPORTED_PRINT }),
      printImposed: async () => ({ ok: false, error: UNSUPPORTED_PRINT }),
      imposePrint: async () => ({ ok: false as const, error: '网页版不支持拼版打印' }),
      releasePrintSheets: async () => undefined,
      saveImposedPdf: async () => ({ ok: false as const, error: '网页版不支持拼版打印' }),
      paperSizes: async () => ({ sizes: [] }),
      printerDuplex: async () => null,
      listPrinters: async () => [],
      printerOptions: async () => [],
      onPrintRequest: () => () => {},

      // ---- certificates: no OS key store in a page ----
      listDigitalSignatures: async () => [],
      listSystemCertificates: async () => ({ certs: [], issues: ['platform-unsupported'] }),
      pickCertificate: async () => null,
      releaseCertificate: () => undefined,
      inspectCertificate: async () => ({ ok: false as const, error: 'cert-store-unsupported' }),
      signWithCertificate: async () => ({
        ok: false as const,
        error: 'cert-store-unsupported',
        message: '网页版不支持证书签名，请在桌面版完成',
      }),

      // ---- reusable signatures: kept in this browser ----
      listSavedSignatures: async () => this.readSavedSignatures(),
      addSavedSignature: async (data) => {
        const next: SavedSignature[] = [
          { id: crypto.randomUUID(), createdAt: Date.now(), data },
          ...this.readSavedSignatures(),
        ].slice(0, SIGNATURE_STORE_CAP)
        this.writeSavedSignatures(next)
        return next
      },
      removeSavedSignature: async (id: string) => {
        const next = this.readSavedSignatures().filter((entry) => entry.id !== id)
        this.writeSavedSignatures(next)
        return next
      },

      // ---- appearance / settings ----
      getLanguage: async () => this.language,
      onLanguageChanged: () => () => {},
      getTheme: async () => 'system',
      onThemeChanged: () => () => {},
      getAiPanelPrefs: async () => DEFAULT_AI_PANEL_PREFS,
      setAiPanelPrefs: async () => DEFAULT_AI_PANEL_PREFS,
      onAiPanelPrefsChanged: () => () => {},
      onChromePressed: () => () => {},
      getUsername: async () => this.session.displayName,
      onUsernameChanged: () => () => {},
      getDefaultZoom: async () => 'width',
      setDirty: () => undefined,
      onCloseSaveRequest: () => () => {},
      sendCloseSaveResult: () => undefined,
      onSaveAsRequest: () => () => {},
      sendSaveAsResult: () => undefined,
      onSaveAsFlow: () => () => {},
      onFileRenamed: () => () => {},

      // ---- AI: answers with an inline "not configured" error instead of hanging ----
      getAiSettings: async () => defaultAiSettings(),
      setAiSettings: async () => undefined,
      onAiSettingsChanged: () => () => {},
      openAiModelSettings: async () => undefined,
      openSkillsSettings: async () => undefined,
      skillsList: async () => [],
      skillText: async () => '',
      gskStatus: async () => ({ loggedIn: false }),
      imageSearch: async () => ({ images: [], method: 'error', error: '网页版未配置图片搜索' }),
      fetchImage: async () => null,
      generateImage: async () => ({ error: '网页版未配置图片生成' }),
      aiStream: async (request: AiStreamRequest) => {
        queueMicrotask(() => {
          for (const listener of this.aiListeners) {
            listener({ requestId: request.requestId, type: 'error', error: '网页版未配置 AI 服务' })
          }
        })
      },
      aiStreamCancel: async () => undefined,
      onAiStream: (handler: (chunk: AiStreamChunk) => void) => {
        this.aiListeners.add(handler)
        return () => {
          this.aiListeners.delete(handler)
        }
      },
    }
    return createWebHost<PdfApi>(overrides)
  }
}

/**
 * Install the browser `window.pdfApi` (and a minimal `window.projectApi`) before
 * the editor boots, so the renderer's first `consumePending()` opens the
 * document named by `?doc=<id>` (or the newest PDF).
 */
export async function installPdfWebHost(): Promise<{ session: HostSession }> {
  const session = await requireSession()
  const host = new PdfWebHost(session, normalizeLang(navigator.language))
  installWebHost('pdfApi', host.build())
  installWebHost(
    'projectApi',
    createWebHost(
      {},
      {
        values: {
          listChats: [],
          loadChat: [],
          // The AI panel keys a chat by file; a stable id keeps it from breaking
          // while nothing is persisted in this build.
          resolveChat: async (args: { filePath: string | null }) => ({
            projectId: `web-${args.filePath ?? 'local'}`,
            chatId: 'main',
          }),
          appendChat: async () => undefined,
          rebindChat: async () => null,
        },
      },
    ),
  )
  return { session }
}
