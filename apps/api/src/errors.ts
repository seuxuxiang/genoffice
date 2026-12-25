import type { HostApiErrorCode, HostApiErrorPayload } from '@genoffice/host-contract'

/** A failure with an HTTP face; the server serialises it as `{ error: {...} }`. */
export class ApiError extends Error {
  constructor(
    readonly status: number,
    readonly code: HostApiErrorCode,
    message: string,
    readonly details?: unknown,
  ) {
    super(message)
    this.name = 'ApiError'
  }

  toPayload(): HostApiErrorPayload {
    return { error: { code: this.code, message: this.message, ...(this.details ? { details: this.details } : {}) } }
  }
}

export const badRequest = (message: string): ApiError => new ApiError(400, 'bad-request', message)
export const notFound = (message = '文档不存在'): ApiError => new ApiError(404, 'not-found', message)
export const conflict = (message = '文档已被其他窗口修改'): ApiError => new ApiError(409, 'conflict', message)
export const unauthorized = (message = '未登录'): ApiError => new ApiError(401, 'unauthorized', message)
export const csrfRejected = (): ApiError => new ApiError(403, 'csrf', 'CSRF 校验失败，请刷新页面后重试')
export const tooLarge = (message: string): ApiError => new ApiError(413, 'payload-too-large', message)
