import { parseBoardPicture, type BoardPicture } from '@genoffice/api-contract/board-picture'

// Keep pictures on the user's device. Only the selected editor receives the
// image; the discovery channel carries readiness and focus times, never bytes.
const discovery = 'genoffice:board:targets'
const id = () => Array.from(crypto.getRandomValues(new Uint32Array(4))).join('-')
const tabId = id()
const target = location.pathname.split('/')[1]
const pending = new Set<string>()
let lastFocus = Date.now()
let ready = false

export function markBoardTargetReady() {
  if (ready || !('BroadcastChannel' in window) || !['docs', 'slides'].includes(target)) return
  const params = new URLSearchParams(location.search)
  if (params.has('exportJob') || params.get('mode') === 'audience') return
  ready = true
  window.addEventListener('focus', () => {
    lastFocus = Date.now()
  })
  const targets = new BroadcastChannel(discovery)
  const inbox = new BroadcastChannel(discovery + ':' + tabId)
  const announce = (requestId: string) => targets.postMessage({ requestId, tabId, lastFocus })
  targets.onmessage = ({ data }) => {
    if (data?.target === target && typeof data.requestId === 'string') announce(data.requestId)
  }
  inbox.onmessage = ({ data }) => {
    const requestId = data?.requestId
    if (typeof requestId !== 'string' || pending.has(requestId)) return
    const { dataUrl, base64, width, height } = parseBoardPicture(
      data.dataUrl,
      data.width,
      data.height,
    )
    pending.add(requestId)
    const dispatch = (
      window as Window & { __genofficeWebDispatch?: (channel: string, args: unknown[]) => void }
    ).__genofficeWebDispatch
    if (target === 'docs')
      dispatch?.('docs:mcp-command', [
        { requestId, command: 'insert_picture_at_selection', payload: { dataUrl } },
      ])
    else dispatch?.('slides:external-picture', [{ requestId, base64, width, height }])
  }
  const initial = new URLSearchParams(location.hash.slice(1)).get('board')
  if (initial) {
    history.replaceState(history.state, '', location.pathname + location.search)
    announce(initial)
  }
}

export function reportBoardPicture(requestId: unknown, ok: unknown) {
  if (typeof requestId !== 'string' || !pending.delete(requestId)) return
  const reply = new BroadcastChannel(discovery + ':' + requestId)
  reply.postMessage(ok === true)
  reply.close()
  if (ok === true) window.focus()
}

export async function copyBoardPicture([url, w, h]: unknown[]) {
  const { base64 } = parseBoardPicture(url, w, h)
  const bytes = Uint8Array.from(atob(base64), (ch) => ch.charCodeAt(0))
  await navigator.clipboard.write([
    new ClipboardItem({ 'image/png': new Blob([bytes], { type: 'image/png' }) }),
  ])
}

export function insertBoardPicture([kind, url, w, h]: unknown[]) {
  if (kind !== 'docs' && kind !== 'slides') throw new Error('Invalid insert target.')
  const picture = parseBoardPicture(url, w, h)
  return deliver(kind, picture)
}

async function deliver(kind: 'slides' | 'docs', { dataUrl, width, height }: BoardPicture) {
  const requestId = id()
  const targets = new BroadcastChannel(discovery)
  const reply = new BroadcastChannel(discovery + ':' + requestId)
  let timer: number | undefined
  let select: number | undefined
  try {
    await new Promise<void>((resolve, reject) => {
      let chosen: { tabId: string; lastFocus: number } | undefined
      let opening = false
      let sent = false
      const send = (tab: string) => {
        sent = true
        const inbox = new BroadcastChannel(discovery + ':' + tab)
        inbox.postMessage({ requestId, dataUrl, width, height })
        inbox.close()
      }
      reply.onmessage = ({ data }) =>
        data === true ? resolve() : reject(new Error('The editor could not insert the picture.'))
      targets.onmessage = ({ data }) => {
        if (sent || data?.requestId !== requestId || typeof data.tabId !== 'string') return
        if (opening) send(data.tabId)
        else if (!chosen || data.lastFocus > chosen.lastFocus) chosen = data
      }
      timer = window.setTimeout(() => reject(new Error('The editor did not respond.')), 20000)
      select = window.setTimeout(() => {
        if (chosen) return send(chosen.tabId)
        opening = true
        const blank = window.open('/' + kind + '/?new=1#board=' + requestId, '_blank')
        if (!blank) reject(new Error('Allow popups to open a new editor.'))
      }, 150)
      targets.postMessage({ requestId, target: kind })
    })
  } finally {
    window.clearTimeout(timer)
    window.clearTimeout(select)
    reply.close()
    targets.close()
  }
}
