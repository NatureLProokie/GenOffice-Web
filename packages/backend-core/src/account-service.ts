import { HOME_CHANNELS, type AccountLoginEvent, type AccountStatus } from '@genoffice/api-contract'
import type { BackendCore } from './core'
import { rendererStateKey } from './renderer-state-key'

export interface AccountServiceDeps {
  workspace?: { email: string; role: 'admin' | 'member' }
  /** true while a stored GenOffice login key exists */
  loadAuth: () => boolean
  /** installs the main-process proxy before the first network call */
  before?: () => Promise<void>
  loginInfo: () => Promise<{ email?: string; creditBalance?: number } | null>
  logout: () => Promise<void>
  /** clear account-scoped caches (cloud projects) after sign-out */
  onAfterLogout?: () => void
  /** kicks off the device-code login flow; progress arrives via onProgress */
  startLogin?: (onProgress: (event: AccountLoginEvent) => void) => boolean
  /** opens the auth URL in the user's browser */
  openExternal?: (url: string) => void
  onLoginClick?: () => void
  onLoginSuccess?: () => void
}

export function registerAccountService(core: BackendCore, deps: AccountServiceDeps): void {
  let pendingLogin: { owner: string; url: string } | undefined

  core.register(HOME_CHANNELS.accountStatus, async (): Promise<AccountStatus> => {
    if (deps.workspace)
      return {
        loggedIn: true,
        email: deps.workspace.email,
        workspace: { role: deps.workspace.role },
      }
    if (!deps.loadAuth()) return { loggedIn: false }
    await deps.before?.()
    const info = await deps.loginInfo()
    if (info) return { loggedIn: true, email: info.email, creditBalance: info.creditBalance }
    // login-info answering 401 drops an expired key: report signed-out right away
    return { loggedIn: deps.loadAuth() }
  })

  core.register(HOME_CHANNELS.accountLogin, async (_params, ctx) => {
    deps.onLoginClick?.()
    const owner = rendererStateKey(ctx) ?? ctx.transport
    await deps.before?.()
    // open the browser on the first url event only; later events refresh the rescue URL
    let opened = false
    const launched =
      deps.startLogin?.((progress) => {
        if (progress.url) {
          pendingLogin = { owner, url: progress.url }
          if (!opened) {
            opened = true
            void (ctx.openExternal ?? deps.openExternal)?.(progress.url)
          }
        }
        if (progress.phase === 'success' || progress.phase === 'error') pendingLogin = undefined
        if (progress.phase === 'success') deps.onLoginSuccess?.()
        ctx.emit?.(HOME_CHANNELS.accountLoginEvent, progress)
      }) ?? false
    if (launched) ctx.emit?.(HOME_CHANNELS.accountLoginEvent, { phase: 'launched' })
    return launched
  })

  core.register(HOME_CHANNELS.accountLoginOpenUrl, (_params, ctx) => {
    if (pendingLogin?.owner === (rendererStateKey(ctx) ?? ctx.transport))
      return (ctx.openExternal ?? deps.openExternal)?.(pendingLogin.url)
  })

  core.register(HOME_CHANNELS.accountLogout, async () => {
    pendingLogin = undefined
    await deps.logout()
    deps.onAfterLogout?.()
  })
}
