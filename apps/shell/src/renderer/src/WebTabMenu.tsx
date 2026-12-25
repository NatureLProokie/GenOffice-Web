import {
  useEffect,
  useLayoutEffect,
  useRef,
  useState,
  type ReactElement,
  type ReactNode,
} from 'react'
import { createPortal } from 'react-dom'
import { useDismissablePopover, useEscapeLayer } from '@genoffice/ui'
import type { TabKind, TabSummary } from '../../shared/tabs-api'
import { FileBadge } from './file-badge'
import { useI18n } from './locale'

export interface WebTabActions {
  newItems: { ext: string; title: string; action: () => Promise<void> }[]
  navigate: (view: 'recent' | 'starred' | 'ask') => void
  settings: () => void
}

export interface WebMenuTarget {
  kind: 'app' | 'new' | 'tabs'
  button: HTMLButtonElement
}

export function WebTabMenu({
  target,
  actions,
  icons,
  close,
}: {
  target: WebMenuTarget
  actions: WebTabActions
  icons: Record<TabKind, ReactElement>
  close: () => void
}) {
  const { t } = useI18n()
  const { kind, button } = target
  const menu = useRef<HTMLDivElement>(null)
  const [tabs, setTabs] = useState<TabSummary[]>([])
  const dismiss = () => {
    close()
    button.focus()
  }
  useDismissablePopover(true, close, { inside: () => [button, menu.current] })
  useEscapeLayer(true, dismiss)
  useEffect(() => {
    if (kind === 'tabs') void window.aiOfficeTabs.list().then(setTabs)
  }, [kind])

  // The strip scrolls horizontally and may be zoomed. Position in viewport
  // coordinates outside it, including at the trailing edge and in RTL.
  useLayoutEffect(() => {
    const panel = menu.current!
    const position = () => {
      const rect = button.getBoundingClientRect()
      const start =
        getComputedStyle(button).direction === 'rtl' ? rect.right - panel.offsetWidth : rect.left
      panel.style.left = Math.max(6, Math.min(start, innerWidth - panel.offsetWidth - 6)) + 'px'
      panel.style.top = rect.bottom + 5 + 'px'
      panel.style.maxHeight = Math.max(0, innerHeight - rect.bottom - 11) + 'px'
    }
    position()
    panel.querySelector('button')?.focus({ preventScroll: true })
    window.addEventListener('resize', position)
    return () => window.removeEventListener('resize', position)
  }, [button, tabs])

  const item = (id: string, label: string, action: () => void, icon?: ReactNode) => (
    <button
      type="button"
      role="menuitem"
      key={id}
      data-action={id}
      tabIndex={-1}
      title={label}
      onClick={() => {
        dismiss()
        action()
      }}
    >
      {icon}
      <span>{label}</span>
    </button>
  )
  const open = item(
    'open',
    t('openLocal'),
    () => void window.aiOffice.browse(),
    <svg
      width="18"
      height="18"
      viewBox="0 0 24 24"
      fill="none"
      stroke="currentColor"
      strokeWidth="1.6"
      strokeLinejoin="round"
      aria-hidden="true"
    >
      <path d="M3 18V5a1 1 0 011-1h5l2 3h8a1 1 0 011 1v3M3 19h16l3-8H6l-3 8Z" />
    </svg>,
  )
  const divider = <div role="separator" className="row-menu-divider" />
  return createPortal(
    <div
      ref={menu}
      role="menu"
      className="web-tab-menu"
      aria-label={button.getAttribute('aria-label') ?? undefined}
      onKeyDown={(event) => {
        if (event.key === 'Tab') {
          dismiss()
          return
        }
        const items = Array.from(event.currentTarget.querySelectorAll('button'))
        const i = items.findIndex((entry) => entry === document.activeElement)
        let next: number
        if (event.key === 'ArrowDown') next = (i + 1) % items.length
        else if (event.key === 'ArrowUp') next = (i + items.length - 1) % items.length
        else if (event.key === 'Home') next = 0
        else if (event.key === 'End') next = items.length - 1
        else return
        event.preventDefault()
        items[next]?.focus()
      }}
    >
      {kind === 'app' && (
        <>
          {open}
          {divider}
          {item('recent', t('navRecent'), () => actions.navigate('recent'))}
          {item('starred', t('navStarred'), () => actions.navigate('starred'))}
          {item('ask', t('navAsk'), () => actions.navigate('ask'))}
          {divider}
          {item('settings', t('settings'), actions.settings)}
          {item('help', t('helpContentsLabel'), () => void window.aiOffice.openHelp())}
        </>
      )}
      {kind === 'new' && (
        <>
          {actions.newItems.map(({ ext, title, action }) =>
            item(ext, title, action, <FileBadge ext={ext} size={18} />),
          )}
          {divider}
          {open}
        </>
      )}
      {kind === 'tabs' &&
        tabs.map((tab) =>
          item(
            tab.id,
            tab.title,
            () =>
              tab.kind === 'home'
                ? actions.navigate('recent')
                : void window.aiOfficeTabs.activate(tab.id),
            icons[tab.kind],
          ),
        )}
    </div>,
    document.body,
  )
}
