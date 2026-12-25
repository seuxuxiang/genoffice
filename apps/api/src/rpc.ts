import {
  documentVirtualPath,
  parseDocumentVirtualPath,
  type HostRpcResponse,
  type RequestContext,
} from '@genoffice/host-contract'
import { ApiError } from './errors.js'
import type { ApiConfig } from './config.js'
import type { DocumentRepository } from './repository.js'

export interface RpcDeps {
  store: DocumentRepository
  config: ApiConfig
}

export type RpcHandler = (
  ctx: RequestContext,
  args: unknown[],
  deps: RpcDeps,
) => Promise<unknown> | unknown

function stringArg(args: unknown[], index: number): string {
  const value = args[index]
  return typeof value === 'string' ? value : ''
}

async function openDocumentResult(deps: RpcDeps, ctx: RequestContext, documentId: string) {
  const document = await deps.store.getDocument(ctx.tenantId, documentId)
  if (!document) return null
  return {
    path: documentVirtualPath(document.id, document.name),
    name: document.name,
    // The renderer fetches this exactly once; it is same-origin with the web app.
    dataUrl: `/api/documents/${document.id}/content`,
    hash: document.sha256,
    encrypted: false,
  }
}

/**
 * Compatibility channels for the first web slice. Anything that mutates a
 * document body stays on the REST path (`PUT /content` with If-Match), because
 * only the bridge knows the version it last read.
 */
export const rpcHandlers: Record<string, RpcHandler> = {
  'app:get-language': () => 'zh',
  'app:get-theme': () => 'system',
  'app:get-document-theme': () => 'follow',
  'app:get-auto-save-default': () => ({ on: true, updatedAt: 0 }),
  'app:get-author-name': (ctx) => ({ value: '', fallback: ctx.userId }),
  'docs:recent': async (ctx, _args, deps) => {
    const page = await deps.store.listDocuments(ctx.tenantId, { limit: 50 })
    return page.documents.map((document) => ({
      path: documentVirtualPath(document.id, document.name),
      name: document.name,
      mtimeMs: Date.parse(document.updatedAt),
      sizeBytes: document.sizeBytes,
    }))
  },
  'docs:consume-pending-open': (ctx, args, deps) => {
    const id = stringArg(args, 0)
    return id ? openDocumentResult(deps, ctx, id) : null
  },
  'docs:open-path': (ctx, args, deps) => {
    const id = parseDocumentVirtualPath(stringArg(args, 0))
    return id ? openDocumentResult(deps, ctx, id) : null
  },
  'docs:file-info': async (ctx, args, deps) => {
    const id = parseDocumentVirtualPath(stringArg(args, 0))
    const document = id ? await deps.store.getDocument(ctx.tenantId, id) : null
    return document
      ? {
          path: documentVirtualPath(document.id, document.name),
          name: document.name,
          sizeBytes: document.sizeBytes,
          mtimeMs: Date.parse(document.updatedAt),
          readOnly: false,
        }
      : null
  },
}

export async function dispatchRpc(
  ctx: RequestContext,
  request: { c: string; a: unknown[] },
  deps: RpcDeps,
): Promise<HostRpcResponse> {
  const handler = rpcHandlers[request.c]
  if (!handler) {
    return {
      ok: false,
      error: { code: 'unknown_channel', message: `unknown host channel: ${request.c}` },
    }
  }
  try {
    return { ok: true, result: await handler(ctx, request.a, deps) }
  } catch (err) {
    if (err instanceof ApiError) {
      return { ok: false, error: { code: err.code, message: err.message } }
    }
    console.error('[api] rpc failed', request.c, err)
    return { ok: false, error: { code: 'internal', message: 'internal error' } }
  }
}
