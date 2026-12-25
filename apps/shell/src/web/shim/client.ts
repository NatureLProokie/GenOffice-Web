import { decodeFrame, encodeFrame } from '../serialize'
import { printInBrowser } from './print'
import { activateBrowserTab, browserTabs, openBrowserPage } from './browser-tabs'
import {
  markCopy,
  attachCopyPreview,
  readSlidePaste,
  slideClipboardFormats,
} from './slides-clipboard'
import {
  copyBoardPicture,
  insertBoardPicture,
  markBoardTargetReady,
  reportBoardPicture,
} from './board-picture'
import { captureScreen, screenChoices, changeFullscreen, editClipboard } from './browser-media'
import { startPresenter, endPresenter, fromPresenter, showEvent, swapScreens } from './presenter'
import { attachUpload, canTransfer, downloadLink, label } from './file-picker'

/**
 * The one WebSocket per browser tab. Connects to the URL the page was served
 * from (so the server can tell which app the tab is), moves IPC frames in both
 * directions, hosts the dialog overlay that stands in for native dialogs, and
 * keeps stray OS-file drops from navigating the tab away.
 */

interface PendingInvoke {
  resolve: (value: unknown) => void
  reject: (err: Error) => void
}

interface DialogRequest {
  id: number
  options: {
    kind: 'save' | 'open' | 'message'
    picker?: string
    title?: string
    defaultPath?: string
    buttonLabel?: string
    filters?: { name: string; extensions: string[] }[]
    properties?: string[]
    message?: string
    detail?: string
    buttons?: string[]
  }
}

interface DirEntry {
  downloadable?: boolean
  name: string
  dir: boolean
}

const pendingInvokes = new Map<number, PendingInvoke>()
const pendingDialogList = new Map<number, (entries: DirEntry[]) => void>()
const pendingDialogValidate = new Map<number, (path: string | null) => void>()
const pendingDialogStarts = new Map<number, (dirs: string[]) => void>()
let nextId = 1
let ws: WebSocket | null = null
const startupFrames: string[] = []
let bootedAt = Date.now()

function wsUrl(): string {
  const proto = location.protocol === 'https:' ? 'wss:' : 'ws:'
  return `${proto}//${location.host}${location.pathname}${location.search}`
}

function call(frame: Record<string, unknown>): void {
  if (ws?.readyState === WebSocket.CONNECTING) startupFrames.push(encodeFrame(frame))
  else if (ws?.readyState === WebSocket.OPEN) ws.send(encodeFrame(frame))
  else throw new Error('web bridge closed')
}

async function invoke(channel: string, args: unknown[]): Promise<unknown> {
  const shared = fromPresenter(channel, args)
  if (shared) return shared
  switch (channel) {
    case 'tabs:list':
      return browserTabs()
    case 'tabs:activate':
      return activateBrowserTab(args[0])
    case 'whiteboard:copy-picture':
      return copyBoardPicture(args)
    case 'whiteboard:insert-picture':
      return insertBoardPicture(args)
    case 'whiteboard:load': {
      const initial = (await request(channel, args)) as object
      return { ...initial, insertTargets: 'BroadcastChannel' in window }
    }
    case 'docs:capture-window':
      return null // Browsers cannot silently capture a tab for an export progress overlay.
    case 'slides:show-fullscreen':
      return changeFullscreen(args[0] === true)
    case 'slides:screen-sources':
      return screenChoices()
    case 'slides:capture-screen-source':
      return captureScreen().catch(() => null)
    case 'slides:microphone-access':
      // getUserMedia in the recorder will request permission in this tab.
      return typeof navigator.mediaDevices?.getUserMedia === 'function'
    case 'slides:show-character-viewer':
      return false // Use the editor's own character picker.
    case 'slides:copy-elements':
    case 'slides:copy-slides': {
      const result = await request(channel, args)
      if (result) {
        const op = args[0] as { clipboardToken?: string; pngs?: string[] }
        await markCopy(
          op.clipboardToken ?? crypto.getRandomValues(new Uint32Array(4)).join('-'),
          op.pngs?.[0],
        )
      }
      return result
    }
    case 'slides:copy-elements-image':
      return attachCopyPreview(args[0], args[1])
    case 'slides:clipboard-external':
      return readSlidePaste(args[0], (await request(channel, args)) as { kind: string })
    case 'slides:clipboard-contents':
      return slideClipboardFormats((await request(channel, args)) as { source: string })
    case 'slides:clipboard-probe':
      return !!navigator.clipboard?.read || request(channel, args)
    case 'slides:native-clipboard':
      return editClipboard(args[0])
    case 'slides:presenter-start':
      return startPresenter(invoke)
    case 'slides:presenter-swap':
      return swapScreens()
    case 'slides:presenter-end':
      return endPresenter()
    case 'slides:audience-ready':
      return null
    case 'docs:printers':
    case 'pdf:printers':
    case 'pdf:printer-options':
    case 'workbook:list-printers':
    case 'slides:printers':
    case 'slides:printer-options':
      return []
    case 'pdf:printer-duplex':
      return null
    case 'docs:print':
    case 'pdf:print':
    case 'slides:print':
    case 'workbook:print':
      return printInBrowser(channel, args[0])
  }
  if (channel === 'docs:copy-image-to-clipboard') {
    if (!navigator.clipboard?.write || typeof ClipboardItem === 'undefined') return false
    const prepared = invoke('docs:prepare-image-copy', args).then(async (raw) => {
      const image = raw as { dataBase64: string; mime: string; html: string } | null
      if (!image) throw new Error('Invalid clipboard image')
      const binary = atob(image.dataBase64)
      const bytes = Uint8Array.from(binary, (char) => char.charCodeAt(0))
      const blob = new Blob([bytes], { type: image.mime })
      const bitmap = await createImageBitmap(blob)
      try {
        const canvas = document.createElement('canvas')
        canvas.width = bitmap.width
        canvas.height = bitmap.height
        const context = canvas.getContext('2d')
        if (!context) throw new Error('Image conversion is unavailable')
        context.drawImage(bitmap, 0, 0)
        const png = await new Promise<Blob>((resolve, reject) =>
          canvas.toBlob(
            (result) => (result ? resolve(result) : reject(new Error('Invalid image'))),
            'image/png',
          ),
        )
        return { png, html: new Blob([image.html], { type: 'text/html' }) }
      } finally {
        bitmap.close()
      }
    })
    try {
      await navigator.clipboard.write([
        new ClipboardItem({
          'image/png': prepared.then((image) => image.png),
          'text/html': prepared.then((image) => image.html),
        }),
      ])
      return true
    } catch {
      await prepared.catch(() => undefined)
      return false
    }
  }
  if (channel === 'integrations:copy-text') {
    const text = args[0]
    if (typeof text !== 'string') return
    if (navigator.clipboard?.writeText) return navigator.clipboard.writeText(text)
    const previous = document.activeElement
    const field = document.createElement('textarea')
    field.value = text
    field.setAttribute('readonly', '')
    field.style.cssText = 'position:fixed;opacity:0'
    document.body.append(field)
    try {
      field.select()
      if (!document.execCommand('copy')) throw new Error('Clipboard access is unavailable')
    } finally {
      field.remove()
      if (previous instanceof HTMLElement) previous.focus()
    }
    return
  }
  return request(channel, args)
}

function request(channel: string, args: unknown[]): Promise<unknown> {
  return new Promise((resolve, reject) => {
    const id = nextId++
    call({ t: 'invoke', id, channel, args })
    pendingInvokes.set(id, { resolve, reject })
  })
}

function guardChanges(event: BeforeUnloadEvent): void {
  event.preventDefault()
  event.returnValue = true
}

function send(channel: string, args: unknown[]): void {
  // Browser tabs own their close prompt; native menus and window controls have
  // no peer on the Node server. PDF also needs dirty state for Save As.
  switch (channel) {
    case 'slides:presenter-sync':
      return showEvent('slides:show-sync', args)
    case 'slides:presenter-ink':
      return showEvent('slides:show-ink', args)
    case 'slides:audience-nav':
      void fromPresenter(channel, args)
      return
    case 'html:provisional-title':
      if (typeof args[0] === 'string' && args[0]) document.title = args[0]
      return
    case 'markdown:dirty-changed':
    case 'html:dirty-changed':
    case 'pdf:dirty-changed':
    case 'workbook:pending-edits':
      if (args[0] === true || (typeof args[0] === 'number' && args[0] > 0))
        window.addEventListener('beforeunload', guardChanges)
      else window.removeEventListener('beforeunload', guardChanges)
      if (channel !== 'pdf:dirty-changed') return
      break
    case 'docs:mcp-ready':
    case 'slides:command-state':
      return markBoardTargetReady()
    case 'docs:mcp-result': {
      const result = args[0] as { requestId?: unknown; ok?: unknown }
      return reportBoardPicture(result?.requestId, result?.ok)
    }
    case 'slides:external-picture-result':
      return reportBoardPicture(args[0], args[1])
    case 'sheets:mcp-ready':
    case 'docs:command-state':
    case 'docs:context-menu-arm':
    case 'docs:context-menu-claim':
    case 'docs:doc-key-overrides':
    case 'docs:paste-plain-armed':
    case 'slides:autosave-pref':
    case 'tabs:chrome-pressed':
    case 'tabs:dock-index':
    case 'tabs:drag-torn-window':
      return
  }
  if (ws && ws.readyState <= WebSocket.OPEN) call({ t: 'send', channel, args })
}

function failAllPending(err: Error): void {
  for (const p of pendingInvokes.values()) p.reject(err)
  pendingInvokes.clear()
}

function onMessage(text: string): void {
  let frame: Record<string, unknown>
  try {
    frame = decodeFrame(text) as Record<string, unknown>
  } catch {
    return
  }
  const t = frame.t
  if (t === 'reply') {
    const p = pendingInvokes.get(Number(frame.id))
    if (!p) return
    pendingInvokes.delete(Number(frame.id))
    if (frame.ok === true) p.resolve(frame.value)
    else p.reject(new Error(String(frame.error)))
  } else if (t === 'event') {
    const channel = String(frame.channel)
    const args = Array.isArray(frame.args) ? frame.args : []
    if (channel === 'web:dialog') {
      const req = args[0] as DialogRequest | undefined
      if (req) showDialogOverlay(req)
      return
    }
    const dispatch = (window as unknown as Record<string, unknown>).__genofficeWebDispatch as
      ((channel: string, args: unknown[]) => void) | undefined
    if (channel === 'slides:deck-changed') showEvent(channel, args)
    dispatch?.(channel, args)
  } else if (t === 'dialog-list-reply') {
    pendingDialogList.get(Number(frame.id))?.((frame.entries as DirEntry[]) ?? [])
    pendingDialogList.delete(Number(frame.id))
  } else if (t === 'dialog-validate-reply') {
    pendingDialogValidate.get(Number(frame.id))?.((frame.path as string | null) ?? null)
    pendingDialogValidate.delete(Number(frame.id))
  } else if (t === 'dialog-start-dirs-reply') {
    pendingDialogStarts.get(Number(frame.id))?.((frame.dirs as string[]) ?? [])
    pendingDialogStarts.delete(Number(frame.id))
  } else if (t === 'download-url' && typeof frame.url === 'string') {
    const link = document.createElement('a')
    link.href = frame.url
    link.download = typeof frame.name === 'string' ? frame.name : ''
    link.click()
  } else if (t === 'open-url' && typeof frame.url === 'string') {
    openBrowserPage(frame.url)
  }
}

const usesAccounts = document.currentScript?.hasAttribute('data-accounts') === true
function returnToLogin(): void {
  sessionStorage.clear()
  location.replace('/login')
}
if (usesAccounts && typeof BroadcastChannel === 'function') {
  const account = new BroadcastChannel('genoffice:account')
  account.onmessage = returnToLogin
}

function connect(): void {
  bootedAt = Date.now()
  const socket = new WebSocket(wsUrl())
  let connected = false
  ws = socket
  socket.onopen = () => {
    connected = true
    for (const frame of startupFrames.splice(0)) socket.send(frame)
  }
  socket.onmessage = (ev) => onMessage(String(ev.data))
  socket.onclose = async () => {
    startupFrames.length = 0
    ws = null
    failAllPending(new Error('web bridge closed'))
    if (usesAccounts) {
      // Keep this page alive through a container restart. A navigation while
      // the gateway is down would strand the tab on a browser error page.
      for (const delay of [0, 500, 1000, 2000, 3000, 5000, 8000, 10000]) {
        if (delay) await new Promise((resolve) => setTimeout(resolve, delay))
        const session = await fetch('/__account/session', { signal: AbortSignal.timeout(3000) })
          .then((response) => (response.ok ? response.json() : undefined))
          .catch(() => undefined)
        if (session?.user === null) {
          localStorage.clear()
          returnToLogin()
          return
        }
        if (!session?.user) continue
        if (connected) location.reload()
        else showLostOverlay()
        return
      }
      showLostOverlay()
      return
    }
    // a fresh load re-seeds the tab's pending state cleanly; a boot that never
    // connected (server gone) would loop, so only reload a page that worked
    if (Date.now() - bootedAt > 5000) {
      location.reload()
    } else {
      showLostOverlay()
    }
  }
}

// ---- the dialog overlay (native dialogs live on the server machine) ----

function overlayHost(): HTMLDivElement {
  let host = document.getElementById('genoffice-web-dialog') as HTMLDivElement | null
  if (!host) {
    host = document.createElement('div')
    host.id = 'genoffice-web-dialog'
    host.style.cssText =
      'position:fixed;inset:0;background:rgba(15,18,22,.45);z-index:2147483646;display:flex;align-items:center;justify-content:center;font-family:-apple-system,system-ui,sans-serif'
    document.body.appendChild(host)
  }
  return host
}

function toast(text: string): void {
  const el = document.createElement('div')
  el.textContent = text
  el.style.cssText =
    'position:fixed;left:50%;bottom:28px;transform:translateX(-50%);background:var(--text,#1f2328);color:var(--surface,#fff);padding:8px 14px;border-radius:var(--radius-4,8px);z-index:2147483647;font:13px -apple-system,system-ui,sans-serif'
  document.body.appendChild(el)
  setTimeout(() => el.remove(), 3200)
}

function requestDialogList(dir: string, exts: string[]): Promise<DirEntry[]> {
  return new Promise((resolve) => {
    const id = nextId++
    pendingDialogList.set(id, resolve)
    call({ t: 'dialog-list', id, dir, exts })
    setTimeout(() => {
      if (pendingDialogList.delete(id)) resolve([])
    }, 8000)
  })
}

function requestDialogStarts(defaultPath?: string): Promise<string[]> {
  return new Promise((resolve) => {
    const id = nextId++
    pendingDialogStarts.set(id, resolve)
    call({ t: 'dialog-start-dirs', id, defaultPath })
    setTimeout(() => {
      if (pendingDialogStarts.delete(id)) resolve([])
    }, 8000)
  })
}

function validateDialogPath(path: string, kind: 'save' | 'open'): Promise<string | null> {
  return new Promise((resolve) => {
    const id = nextId++
    pendingDialogValidate.set(id, resolve)
    call({ t: 'dialog-validate', id, path, kind })
    setTimeout(() => {
      if (pendingDialogValidate.delete(id)) resolve(null)
    }, 8000)
  })
}

function childPath(dir: string, name: string): string {
  const sep = dir.includes('\\') && !dir.includes('/') ? '\\' : '/'
  return dir.replace(/[\\/]+$/, '') + sep + name
}

function parentDir(dir: string): string {
  const trimmed = dir.replace(/[\\/]+$/, '')
  const i = Math.max(trimmed.lastIndexOf('/'), trimmed.lastIndexOf('\\'))
  if (i < 0) return dir
  const parent = trimmed.slice(0, i)
  if (/^[A-Za-z]:$/.test(parent)) return `${parent}\\`
  return parent || '/'
}

let droppedFiles: File[] | undefined

function showDialogOverlay(req: DialogRequest): void {
  if (req.options.kind === 'message') {
    showMessageOverlay(req)
    return
  }
  const kind = req.options.kind
  const directoryPicker = req.options.properties?.includes('openDirectory') === true
  const multiple = kind === 'open' && req.options.properties?.includes('multiSelections') === true
  const filters = req.options.filters?.flatMap((f) => f.extensions) ?? []
  const exts = directoryPicker || filters.includes('*') ? [] : Array.from(new Set(filters))
  const lifetime = new AbortController()
  const selected = new Set<string>()
  const host = overlayHost()
  const panel = document.createElement('div')
  panel.style.cssText =
    'background:var(--surface,#fff);border-radius:var(--radius-8,12px);min-width:460px;max-width:620px;max-height:70vh;display:flex;flex-direction:column;box-shadow:var(--shadow-overlay,0 18px 50px rgba(0,0,0,.3));overflow:hidden'
  panel.innerHTML = `
    <div style="padding:12px 16px;border-bottom:1px solid var(--border,#e4e7ec);font-weight:600;font-size:14px" data-role="title"></div>
    <div style="padding:8px 16px 0;font-size:12px;color:var(--text-secondary,#606366)" data-role="crumbs"></div>
    <div data-role="list" style="flex:1;overflow:auto;margin:8px 16px;border:1px solid var(--border,#e4e7ec);border-radius:var(--radius-4,8px);min-height:220px"></div>
    <div style="padding:0 16px 12px;display:flex;gap:8px;align-items:center" data-role="namer">
      <input data-role="name" style="flex:1;padding:7px 10px;border:1px solid var(--border,#d1d9e0);border-radius:var(--radius-4,8px);font-size:13px" />
    </div>
    <div style="padding:12px 16px;border-top:1px solid var(--border,#e4e7ec);display:flex;justify-content:flex-end;gap:8px">
      <button hidden data-role="upload" style="margin-right:auto;padding:7px 10px;color:var(--accent,#0969da);border:1px solid currentColor;background:var(--surface,#fff);border-radius:8px;cursor:pointer"></button>
      <button data-role="cancel" style="padding:7px 14px;border:1px solid var(--border,#d1d9e0);background:var(--surface,#fff);border-radius:var(--radius-4,8px);cursor:pointer;font-size:13px">Cancel</button>
      <button data-role="ok" style="padding:7px 14px;border:1px solid var(--accent,#0969da);background:var(--accent,#0969da);color:var(--docs-on-accent,#fff);border-radius:var(--radius-4,8px);cursor:pointer;font-size:13px"></button>
    </div>`
  host.appendChild(panel)

  const q = (role: string): HTMLElement =>
    panel.querySelector(`[data-role="${role}"]`) as HTMLElement
  let cwd = ''
  let loading = 0
  const nameInput = q('name') as HTMLInputElement

  q('title').textContent = req.options.title ?? (kind === 'save' ? 'Save' : 'Open')
  q('ok').textContent = req.options.buttonLabel ?? (kind === 'save' ? 'Save' : 'Open')
  if (kind === 'open' || directoryPicker) q('namer').style.display = 'none'
  else if (req.options.defaultPath)
    nameInput.value = req.options.defaultPath.split(/[\\/]/).pop() ?? ''

  async function showDir(dir: string): Promise<void> {
    const generation = ++loading
    const entries = await requestDialogList(dir, exts)
    if (generation !== loading || lifetime.signal.aborted) return
    cwd = dir
    selected.clear()
    if (kind === 'open') nameInput.value = ''
    q('crumbs').textContent = dir
    const list = q('list')
    list.innerHTML = ''
    const parent = document.createElement('div')
    parent.textContent = '…'
    parent.style.cssText = 'padding:4px 10px;cursor:pointer;font-size:13px'
    parent.onclick = () => void showDir(parentDir(dir))
    list.appendChild(parent)
    for (const entry of entries.filter((candidate) => !directoryPicker || candidate.dir)) {
      const row = document.createElement('div')
      row.textContent = (entry.dir ? '📁 ' : '　 ') + entry.name
      row.style.cssText = 'padding:4px 10px;cursor:pointer;font-size:13px;white-space:nowrap'
      row.style.display = 'flex'
      row.onmouseenter = () => (row.style.background = 'var(--hover,#f3f4f6)')
      row.onmouseleave = () => (row.style.background = '')
      if (entry.dir) row.onclick = () => void showDir(childPath(dir, entry.name))
      else {
        if (entry.downloadable)
          row.appendChild(downloadLink(childPath(dir, entry.name), entry.name))
        row.onclick = (event) => {
          if (!multiple || (!event.ctrlKey && !event.metaKey)) {
            selected.clear()
            for (const item of list.querySelectorAll<HTMLElement>('[aria-selected]')) {
              item.removeAttribute('aria-selected')
              item.style.boxShadow = ''
            }
          }
          if (selected.has(entry.name)) selected.delete(entry.name)
          else selected.add(entry.name)
          row.setAttribute('aria-selected', String(selected.has(entry.name)))
          row.style.boxShadow = selected.has(entry.name) ? 'inset 3px 0 var(--accent,#0969da)' : ''
          nameInput.value = entry.name
        }
      }
      row.ondblclick = () => {
        if (!entry.dir && kind === 'open') void confirmSelection()
      }
      list.appendChild(row)
    }
  }

  function respond(paths: string[] | null): void {
    if (lifetime.signal.aborted) return
    lifetime.abort()
    host.remove()
    call({
      t: 'dialog-response',
      id: req.id,
      result:
        paths === null
          ? { canceled: true }
          : { canceled: false, filePath: paths[0], filePaths: paths },
    })
  }

  async function confirmSelection(): Promise<void> {
    if (directoryPicker) {
      if (cwd) respond([cwd])
      return
    }
    const names = kind === 'open' ? [...selected] : [nameInput.value.trim()]
    if (!cwd || !names.length || !names[0]) return
    const paths = await Promise.all(
      names.map((name) => validateDialogPath(childPath(cwd, name), kind)),
    )
    if (!paths.every((path): path is string => path !== null)) {
      toast(kind === 'open' ? 'That file does not exist' : 'That directory does not exist')
      return
    }
    respond(paths)
  }

  if (req.options.picker && kind === 'open' && !directoryPicker) {
    const upload = attachUpload({
      key: req.options.picker,
      multiple,
      extensions: exts,
      panel,
      button: q('upload') as HTMLButtonElement,
      signal: lifetime.signal,
      onPicked: respond,
      onError: toast,
    })
    if (droppedFiles) {
      const files = droppedFiles
      droppedFiles = undefined
      void upload(files)
    }
  }

  q('cancel').onclick = () => respond(null)
  q('ok').onclick = () => void confirmSelection()
  nameInput.addEventListener('keydown', (ev) => {
    if (ev.key === 'Enter') void confirmSelection()
  })

  void requestDialogStarts(req.options.defaultPath).then((dirs) => {
    void showDir(dirs[0] ?? '/')
  })
}

function showMessageOverlay(req: DialogRequest): void {
  const host = overlayHost()
  const panel = document.createElement('div')
  panel.style.cssText =
    'background:var(--surface,#fff);border-radius:var(--radius-8,12px);min-width:380px;max-width:520px;padding:20px;box-shadow:var(--shadow-overlay,0 18px 50px rgba(0,0,0,.3));font-size:14px'
  const buttons = req.options.buttons?.length ? req.options.buttons : ['OK']
  panel.innerHTML = `
    <div style="font-weight:600;margin-bottom:6px">${escapeHtml(req.options.message ?? '')}</div>
    <div style="color:var(--text-secondary,#606366);margin-bottom:16px;white-space:pre-wrap">${escapeHtml(req.options.detail ?? '')}</div>
    <div style="display:flex;justify-content:flex-end;gap:8px" data-role="buttons"></div>`
  host.appendChild(panel)
  const row = panel.querySelector('[data-role="buttons"]') as HTMLElement
  buttons.forEach((label, index) => {
    const btn = document.createElement('button')
    btn.textContent = label
    btn.style.cssText = `padding:7px 14px;border-radius:var(--radius-4,8px);cursor:pointer;font-size:13px;border:1px solid var(--border,#d1d9e0);background:var(--surface,#fff);${index === 0 ? '' : ''}`
    if (index === buttons.length - 1) {
      btn.style.background = 'var(--accent,#0969da)'
      btn.style.borderColor = 'var(--accent,#0969da)'
      btn.style.color = 'var(--docs-on-accent,#fff)'
    }
    btn.onclick = () => {
      host.remove()
      call({ t: 'dialog-response', id: req.id, result: { canceled: false, response: index } })
    }
    row.appendChild(btn)
  })
}

function escapeHtml(text: string): string {
  return text.replace(
    /[&<>"]/g,
    (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c] ?? c,
  )
}

function showLostOverlay(): void {
  const host = overlayHost()
  host.style.background = 'rgba(15,18,22,.85)'
  host.innerHTML =
    '<div style="background:var(--surface,#fff);border-radius:var(--radius-8,12px);padding:24px 28px;font:14px -apple-system,system-ui,sans-serif;max-width:420px;color:var(--text,#242424)">' +
    '<b>GenOffice service disconnected.</b><br><br>' +
    'The local service stopped or restarted. Reload this tab once it is reachable again.</div>'
}

// ---- OS-file drops: a browser tab cannot read dropped local paths, and the
// default navigation would discard the open document ----

function installDropGuard(): void {
  window.addEventListener(
    'dragover',
    (ev) => {
      const e = ev as DragEvent
      if (!e.defaultPrevented && e.dataTransfer?.types.includes('Files')) e.preventDefault()
    },
    false,
  )
  window.addEventListener(
    'drop',
    (ev) => {
      const e = ev as DragEvent
      if (!e.defaultPrevented && e.dataTransfer?.types.includes('Files')) {
        e.preventDefault()
        if (
          canTransfer &&
          location.pathname.startsWith('/home/') &&
          e.dataTransfer.files.length &&
          !document.getElementById('genoffice-web-dialog') &&
          !droppedFiles
        ) {
          droppedFiles = Array.from(e.dataTransfer.files)
          void invoke('home:browse', [])
            .catch(() => toast(label('打开失败', 'Open failed')))
            .finally(() => {
              droppedFiles = undefined
            })
        } else {
          toast(label('请在首页打开本机文件', 'Open files from this device on the Home page'))
        }
      }
    },
    false,
  )
}

connect()
installDropGuard()

;(window as unknown as Record<string, unknown>).__genofficeWebClient = { invoke, send }
