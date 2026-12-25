import type { TabKind, TabSummary } from '../../shared/tabs-api'

// A browser can switch to windows this Home actually opened. Keep the window
// handles local to this page; reopening the URL would lose unsaved edits.
const opened = new Map<string, Window>()
let nextId = 0

function pageKind(url: URL): TabKind | null {
  if (url.origin !== location.origin) return null
  const app = url.pathname.split('/')[1]
  switch (app) {
    case 'home':
      return url.searchParams.get('mode') === 'help' ? 'help' : null
    case 'docs':
    case 'sheets':
    case 'slides':
    case 'pdf':
    case 'markdown':
    case 'html':
    case 'whiteboard':
      return app
    default:
      return null
  }
}

export function openBrowserPage(url: string): void {
  const child = window.open(url, '_blank')
  if (!child) {
    location.assign(url) // popup blocked
    return
  }
  if (location.pathname.startsWith('/home/') && pageKind(new URL(url, location.href))) {
    for (const [id, tab] of opened) if (tab.closed) opened.delete(id)
    opened.set('web-' + ++nextId, child)
  }
}

export function browserTabs(): TabSummary[] {
  const tabs: TabSummary[] = [
    { id: 'home', kind: 'home', title: 'Home', active: true, closable: false },
  ]
  for (const [id, tab] of opened) {
    try {
      if (!tab.closed) {
        const url = new URL(tab.location.href)
        if (url.href === 'about:blank') continue // pending initial navigation
        const kind = pageKind(url)
        if (kind) {
          const name = url.searchParams
            .get('path')
            ?.split(/[\/\\]/)
            .pop()
          const title = name || tab.document.title || kind
          tabs.push({ id, kind, title, active: false, closable: false })
          continue
        }
      }
    } catch {
      // A tab that navigated away may now be cross-origin.
    }
    opened.delete(id)
  }
  return tabs
}

export function activateBrowserTab(id: unknown): void {
  if (id === 'home') window.focus()
  else if (typeof id === 'string' && browserTabs().some((tab) => tab.id === id))
    opened.get(id)?.focus()
}
