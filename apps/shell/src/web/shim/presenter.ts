// A browser audience is another view of the live deck, not another editor
// session. Only the window opened by this presenter may read the show.
type PresenterWindow = Window & {
  __genofficeWebDispatch?: (channel: string, args: unknown[]) => void
  __genofficePresenter?: (source: Window, channel: string, args: unknown[]) => Promise<unknown>
}
const isAudience = new URLSearchParams(location.search).get('mode') === 'audience'
let audience: PresenterWindow | null = null
let lastSync: unknown = null
const showReads = new Set([
  'slides:get-render-slides',
  'slides:get-show-setup',
  'slides:get-transition-info',
  'slides:get-animations',
  'slides:get-shape-keys',
  'slides:media-data',
  'slides:model3d-data',
  'slides:get-transition-sound-url',
  'slides:get-action-sound-url',
])

export function fromPresenter(channel: string, args: unknown[]) {
  if (
    !isAudience ||
    (!showReads.has(channel) &&
      channel !== 'slides:audience-ready' &&
      channel !== 'slides:audience-nav')
  )
    return
  try {
    const parent = window.opener as PresenterWindow | null
    return parent?.__genofficePresenter?.(window, channel, args)
  } catch {
    return undefined
  }
}

export function startPresenter(invoke: (channel: string, args: unknown[]) => Promise<unknown>) {
  if (audience && !audience.closed) return { audience: true }
  const current = window as PresenterWindow
  current.__genofficePresenter = async (source, channel, args) => {
    if (source !== audience || source.closed || source.location.origin !== location.origin)
      return null
    if (channel === 'slides:audience-ready') return structuredClone(lastSync)
    if (channel === 'slides:audience-nav') return current.__genofficeWebDispatch?.(channel, args)
    if (showReads.has(channel)) return structuredClone(await invoke(channel, args))
    return null
  }
  const url = new URL(location.pathname, location.origin)
  url.searchParams.set('mode', 'audience')
  audience = window.open(url, '_blank', 'popup,width=1024,height=720')
  window.addEventListener('pagehide', endPresenter, { once: true })
  return { audience: !!audience }
}

export function showEvent(channel: string, args: unknown[]) {
  if (channel === 'slides:show-sync') lastSync = args[0]
  if (!audience || audience.closed) return
  try {
    audience.__genofficeWebDispatch?.(channel, structuredClone(args))
  } catch {
    // The popup has navigated away from the show.
    audience = null
  }
}

export function swapScreens() {
  if (!audience || audience.closed) return false
  const { screenX, screenY } = window
  window.moveTo(audience.screenX, audience.screenY)
  audience.moveTo(screenX, screenY)
  return screenX !== window.screenX || screenY !== window.screenY
}

export function endPresenter() {
  window.removeEventListener('pagehide', endPresenter)
  delete (window as PresenterWindow).__genofficePresenter
  audience?.close()
  audience = null
  lastSync = null
}
