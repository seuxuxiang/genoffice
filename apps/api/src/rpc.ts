import type { HostRpcRequest, RequestContext } from '@genoffice/host-contract'
import { ApiError, badRequest } from './errors.js'
import type { DocumentRepository } from './repository.js'

export interface RpcDeps {
  store: DocumentRepository
  /** dev-mode presets; the renderer only needs sane defaults before the user picks */
  language?: string
  authorName?: (context: RequestContext) => string
}

/**
 * Legacy channel compatibility. The desktop preload answers these over IPC; the
 * B/S host keeps the same names so renderer code migrates without a rewrite.
 * Anything document-shaped goes through the REST resource API instead.
 */
export async function dispatchRpc(
  context: RequestContext,
  request: HostRpcRequest,
  deps: RpcDeps,
): Promise<unknown> {
  if (!request || typeof request.c !== 'string') throw badRequest('rpc request must carry a channel')
  const args = Array.isArray(request.a) ? request.a : []

  switch (request.c) {
    case 'app:get-language':
      return deps.language ?? 'zh'
    case 'app:get-theme':
      return 'system'
    case 'app:get-document-theme':
      return 'follow'
    case 'app:get-auto-save-default':
      return { on: false, updatedAt: 0 }
    case 'app:get-author-name':
      return deps.authorName ? deps.authorName(context) : context.userId
    case 'docs:recent': {
      const page = await deps.store.listDocuments(context.tenantId, { limit: 20 })
      return page.documents.map((doc) => `genoffice-doc://${doc.id}/${doc.name}`)
    }
    case 'docs:consume-pending-open':
    case 'docs:consume-new-blank':
    case 'docs:consume-ai-doc-content':
    case 'docs:consume-headless-export':
      return null
    case 'docs:file-info': {
      const id = typeof args[0] === 'string' ? args[0] : null
      if (!id) return null
      const doc = await deps.store.getDocument(context.tenantId, id)
      return {
        path: `genoffice-doc://${doc.id}/${doc.name}`,
        sizeBytes: doc.sizeBytes,
        createdMs: Date.parse(doc.createdAt),
        modifiedMs: Date.parse(doc.updatedAt),
      }
    }
    default:
      throw new ApiError(404, 'unknown_channel', `channel ${request.c} is not available`)
  }
}
