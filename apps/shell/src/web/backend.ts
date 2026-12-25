import type { WebBackendAdapter } from '@genoffice/backend-adapter-web'

/** Set once at shell startup so the web bridge/HTTP layer and desktop IPC share the same backend-core. */
let current: WebBackendAdapter | null = null

export function setWebBackend(adapter: WebBackendAdapter | null): void {
  current = adapter
}

export function webBackend(): WebBackendAdapter | null {
  return current
}