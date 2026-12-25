import {
  appForDocumentName,
  HOST_APPS,
  type DocumentMeta,
  type HostAppInfo,
  type HostSession,
} from '@genoffice/host-contract'
import { createDocumentClient, createSessionClient } from '@genoffice/host-bridge'

const documents = createDocumentClient()
const sessions = createSessionClient()

const state = {
  items: [] as DocumentMeta[],
  cursor: undefined as string | undefined,
  query: '',
  app: '',
  loading: false,
}

function $<T extends HTMLElement>(id: string): T {
  const element = document.getElementById(id)
  if (!element) throw new Error(`missing #${id}`)
  return element as T
}

const documentBody = $<HTMLTableSectionElement>('documents')
const emptyHint = $<HTMLParagraphElement>('empty')
const summary = $<HTMLParagraphElement>('document-summary')
const searchInput = $<HTMLInputElement>('search')
const appFilter = $<HTMLSelectElement>('app-filter')
const loadMore = $<HTMLButtonElement>('load-more')
const appsSection = $<HTMLElement>('apps')

let toastTimer: number | undefined
function toast(message: string, kind: 'info' | 'error' = 'info'): void {
  const element = $<HTMLDivElement>('toast')
  element.textContent = message
  element.dataset.kind = kind
  element.hidden = false
  window.clearTimeout(toastTimer)
  toastTimer = window.setTimeout(() => {
    element.hidden = true
  }, kind === 'error' ? 6000 : 3000)
}

function formatBytes(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`
}

function formatTime(ms: number): string {
  if (!ms) return '—'
  const delta = Date.now() - ms
  const minute = 60_000
  if (delta < minute) return '刚刚'
  if (delta < 60 * minute) return `${Math.floor(delta / minute)} 分钟前`
  if (delta < 24 * 60 * minute) return `${Math.floor(delta / (60 * minute))} 小时前`
  if (delta < 7 * 24 * 60 * minute) return `${Math.floor(delta / (24 * 60 * minute))} 天前`
  return new Date(ms).toLocaleDateString('zh-CN')
}

function appOf(doc: DocumentMeta): HostAppInfo {
  return HOST_APPS.find((app) => app.id === doc.appId) ?? HOST_APPS[0]!
}

function openUrl(doc: DocumentMeta): string {
  return `${appOf(doc).path}?doc=${encodeURIComponent(doc.id)}`
}

function renderApps(): void {
  appsSection.replaceChildren(
    ...HOST_APPS.map((app) => {
      const link = document.createElement('a')
      link.className = 'app-card'
      link.href = app.path
      link.dataset.app = app.id
      const badge = document.createElement('span')
      badge.className = 'app-badge'
      badge.textContent = app.name.replace('GenOffice ', '').slice(0, 2)
      const text = document.createElement('div')
      const title = document.createElement('strong')
      title.textContent = app.name.replace('GenOffice ', '')
      const description = document.createElement('p')
      description.textContent = app.description
      text.append(title, description)
      link.append(badge, text)
      return link
    }),
  )
}

function renderTable(reset: boolean): void {
  if (reset) documentBody.replaceChildren()
  for (const doc of state.items) {
    const row = document.createElement('tr')
    row.dataset.id = doc.id

    const nameCell = document.createElement('td')
    const open = document.createElement('a')
    open.href = openUrl(doc)
    open.className = 'doc-name'
    open.textContent = doc.name
    nameCell.append(open)

    const appCell = document.createElement('td')
    const badge = document.createElement('span')
    badge.className = 'app-pill'
    badge.dataset.app = doc.appId
    badge.textContent = appOf(doc).name.replace('GenOffice ', '')
    appCell.append(badge)

    const sizeCell = document.createElement('td')
    sizeCell.textContent = formatBytes(doc.sizeBytes)

    const timeCell = document.createElement('td')
    timeCell.textContent = formatTime(doc.updatedAt)

    const versionCell = document.createElement('td')
    versionCell.textContent = `v${doc.version}`

    const actionsCell = document.createElement('td')
    actionsCell.className = 'row-actions'
    const rename = document.createElement('button')
    rename.type = 'button'
    rename.className = 'ghost'
    rename.textContent = '重命名'
    rename.addEventListener('click', () => void renameDocument(doc))
    const remove = document.createElement('button')
    remove.type = 'button'
    remove.className = 'ghost danger'
    remove.textContent = '删除'
    remove.addEventListener('click', () => void deleteDocument(doc))
    actionsCell.append(rename, remove)

    row.append(nameCell, appCell, sizeCell, timeCell, versionCell, actionsCell)
    documentBody.append(row)
  }
  emptyHint.hidden = state.items.length > 0
  emptyHint.textContent = state.query
    ? `没有匹配“${state.query}”的文档。`
    : '还没有文档，上传一个开始使用。'
}

function renderSummary(): void {
  if (state.loading && state.items.length === 0) {
    summary.textContent = '正在载入…'
    return
  }
  summary.textContent =
    state.items.length === 0 ? '暂无文档' : `共 ${state.items.length} 个文档`
  loadMore.hidden = !state.cursor
}

async function refresh(reset = true): Promise<void> {
  if (state.loading) return
  state.loading = true
  renderSummary()
  try {
    const page = await documents.list({
      app: state.app || undefined,
      q: state.query || undefined,
      cursor: reset ? undefined : state.cursor,
      limit: 50,
    })
    state.items = reset ? page.items : [...state.items, ...page.items]
    state.cursor = page.nextCursor
    renderTable(reset)
  } catch (error) {
    toast(error instanceof Error ? error.message : String(error), 'error')
  } finally {
    state.loading = false
    renderSummary()
  }
}

async function renameDocument(doc: DocumentMeta): Promise<void> {
  const next = window.prompt('新的文件名（保留扩展名）', doc.name)
  if (!next || next === doc.name) return
  try {
    const renamed = await documents.rename(doc.id, next)
    doc.name = renamed.name
    renderTable(true)
    toast('已重命名')
  } catch (error) {
    toast(error instanceof Error ? error.message : String(error), 'error')
  }
}

async function deleteDocument(doc: DocumentMeta): Promise<void> {
  if (!window.confirm(`删除“${doc.name}”？该操作不可撤销。`)) return
  try {
    await documents.remove(doc.id)
    state.items = state.items.filter((item) => item.id !== doc.id)
    renderTable(true)
    renderSummary()
    toast('已删除')
  } catch (error) {
    toast(error instanceof Error ? error.message : String(error), 'error')
  }
}

async function upload(): Promise<void> {
  const input = document.createElement('input')
  input.type = 'file'
  input.multiple = true
  input.addEventListener('change', async () => {
    const files = Array.from(input.files ?? [])
    if (files.length === 0) return
    for (const file of files) {
      const app = appForDocumentName(file.name)
      if (!app) {
        toast(`不支持的文件类型：${file.name}`, 'error')
        continue
      }
      try {
        const created = await documents.create({
          name: file.name,
          appId: app.id,
          data: file,
          mime: file.type || undefined,
        })
        toast(`已上传 ${created.name}`)
      } catch (error) {
        toast(error instanceof Error ? error.message : String(error), 'error')
      }
    }
    await refresh(true)
  })
  input.click()
}

function fillAppFilter(): void {
  for (const app of HOST_APPS) {
    const option = document.createElement('option')
    option.value = app.id
    option.textContent = app.name.replace('GenOffice ', '')
    appFilter.append(option)
  }
}

function wireEvents(): void {
  let searchTimer: number | undefined
  searchInput.addEventListener('input', () => {
    window.clearTimeout(searchTimer)
    searchTimer = window.setTimeout(() => {
      state.query = searchInput.value.trim()
      void refresh(true)
    }, 200)
  })
  appFilter.addEventListener('change', () => {
    state.app = appFilter.value
    void refresh(true)
  })
  loadMore.addEventListener('click', () => void refresh(false))
  $<HTMLButtonElement>('upload').addEventListener('click', () => void upload())
  $<HTMLButtonElement>('logout').addEventListener('click', async () => {
    await sessions.logout().catch(() => {})
    window.location.reload()
  })
}

function showSession(session: HostSession): void {
  $<HTMLSpanElement>('session-name').textContent = session.displayName || session.userId
}

async function main(): Promise<void> {
  renderApps()
  fillAppFilter()
  wireEvents()
  const session = await sessions.me()
  if (session) showSession(session)
  await refresh(true)
}

void main().catch((error: unknown) => {
  summary.textContent = '无法连接服务器'
  toast(error instanceof Error ? error.message : String(error), 'error')
})
