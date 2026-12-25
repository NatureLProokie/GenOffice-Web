import type { ApiContext } from '@genoffice/api-contract'

/** Renderer ids are only unique within their transport adapter. */
export function rendererStateKey(ctx: ApiContext): string | null {
  if (typeof ctx.senderId === 'number') return ctx.transport + ':' + ctx.senderId
  if (typeof ctx.sessionId === 'string' && ctx.sessionId.length > 0) {
    return ctx.transport + ':' + ctx.sessionId
  }
  return null
}
