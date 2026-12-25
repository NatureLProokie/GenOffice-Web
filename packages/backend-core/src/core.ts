import {WorkspacePaths} from './workspace-paths'
import {
  ApiError,
  toApiError,
  type ApiContext,
  type ApiMethod,
  type ApiParams,
  type ApiResult,
  type BackendCoreLike,
} from '@genoffice/api-contract'

export type ApiHandler = (params: unknown, ctx: ApiContext) => unknown | Promise<unknown>

/**
 * Transport-neutral method registry. Adapters never hold business logic:
 * they only translate a transport frame into `invoke(method, params, ctx)`.
 */
export class BackendCore implements BackendCoreLike {
  private readonly handlers = new Map<string, ApiHandler>()
  readonly paths = new WorkspacePaths()

  register<M extends ApiMethod>(
    method: M,
    handler: (params: ApiParams<M>, ctx: ApiContext) => ApiResult<M> | Promise<ApiResult<M>>,
  ): this
  register(method: string, handler: ApiHandler): this
  register(method: string, handler: ApiHandler): this {
    this.handlers.set(method, handler)
    return this
  }

  has(method: string): boolean {
    return this.handlers.has(method)
  }

  methods(): string[] {
    return [...this.handlers.keys()]
  }

  async invoke(method: string, params?: unknown, ctx?: ApiContext): Promise<unknown> {
    return this.invokeSync(method, params, ctx)
  }

  /** Invoke a method without forcing synchronous handlers through a Promise.
   * Electron one-way events use this to preserve their fire-and-forget semantics;
   * asynchronous handlers still return their Promise to the caller.
   */
  invokeSync(method: string, params?: unknown, ctx?: ApiContext): unknown {
    const handler = this.handlers.get(method)
    if (!handler) throw new ApiError('not-found', `No backend method "${method}"`)
    try {
      const result = handler(params, ctx ?? { transport: 'direct' })
      if (result && typeof (result as Promise<unknown>).then === 'function') {
        return (result as Promise<unknown>).catch((error: unknown) => {
          throw toApiError(error)
        })
      }
      return result
    } catch (error) {
      throw toApiError(error)
    }
  }
}
