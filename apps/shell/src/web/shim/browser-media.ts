import { label } from './file-picker'

// The browser withholds source names until the user chooses a surface.
export function screenChoices() {
  if (!navigator.mediaDevices?.getDisplayMedia) return { status: 'denied', sources: [] }
  return {
    status: 'ok',
    sources: [
      {
        kind: 'window',
        id: 'whole',
        thumbnail: '',
        name: label('选择并插入', 'Choose and insert'),
      },
      { kind: 'screen', id: 'clip', thumbnail: '', name: label('选择并裁剪', 'Choose and crop') },
    ],
  }
}

export async function captureScreen() {
  const stream = await navigator.mediaDevices.getDisplayMedia({ audio: false, video: true })
  const video = document.createElement('video')
  try {
    video.muted = true
    video.srcObject = stream
    await video.play()
    const width = video.videoWidth,
      height = video.videoHeight
    if (!width || !height) return null
    const canvas = document.createElement('canvas')
    canvas.width = width
    canvas.height = height
    const ctx = canvas.getContext('2d')
    if (!ctx) return null
    ctx.drawImage(video, 0, 0)
    return { base64: canvas.toDataURL('image/png').split(',')[1], width, height }
  } finally {
    stream.getTracks().forEach((track) => track.stop())
    video.srcObject = null
  }
}

export async function editClipboard(action: unknown) {
  if (action === 'cut' || action === 'copy') {
    document.execCommand(action)
    return
  }
  if (action !== 'paste' && action !== 'pasteAndMatchStyle') return
  const target = document.activeElement
  const text = await navigator.clipboard?.readText().catch(() => null)
  if (!text || !target || target !== document.activeElement) return
  const data = new DataTransfer()
  data.setData('text/plain', text)
  const paste = new ClipboardEvent('paste', {
    clipboardData: data,
    bubbles: true,
    cancelable: true,
  })
  if (target.dispatchEvent(paste)) document.execCommand('insertText', false, text)
}

export async function changeFullscreen(on: boolean) {
  try {
    if (on && !document.fullscreenElement) await document.documentElement.requestFullscreen()
    if (!on && document.fullscreenElement) await document.exitFullscreen()
  } catch {
    // A denied request still leaves the slide show available in the tab.
  }
}
