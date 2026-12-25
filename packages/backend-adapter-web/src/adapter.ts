import type { ApiContext, BackendCoreLike } from '@genoffice/api-contract'

/**
 * Browser-facing adapter. The WebSocket transport in apps/shell/web calls
 * `invoke` for methods the core owns; an HTTP JSON endpoint and a standalone
 * Node server use the same object. No Electron import lives here.
 */
export interface WebBackendAdapter {
  has(method: string): boolean
  methods(): string[]
  invoke(method: string, params?: unknown, ctx?: Partial<ApiContext>): Promise<unknown>
}

export function createWebBackend(core: BackendCoreLike): WebBackendAdapter {
  return {
    has: (method) => core.has(method),
    methods: () => [...(core.methods?.() ?? [])],
    invoke: (method, params, ctx) =>
      core.invoke(method, params, { ...ctx, transport: ctx?.transport ?? 'web' }),
  }
}