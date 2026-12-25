// The core owns editable slides/shapes. Mark their OS preview so pasting
// back into Slides retains the original objects instead of flattening them.
const marker = 'web application/x-genoffice-slides'
const lastCopy = 'genoffice:slides:copy'

export async function markCopy(token: string, png?: string): Promise<boolean> {
  try {
    localStorage.setItem(lastCopy, token)
    if (!navigator.clipboard?.write || !window.ClipboardItem) return false
    const data: Record<string, Blob> = { [marker]: new Blob([token], { type: marker.slice(4) }) }
    if (png) {
      const bytes = Uint8Array.from(atob(png), (ch) => ch.charCodeAt(0))
      data['image/png'] = new Blob([bytes], { type: 'image/png' })
    }
    await navigator.clipboard.write([new ClipboardItem(data)])
    if (localStorage.getItem(lastCopy) === token) localStorage.setItem(lastCopy, 'marked:' + token)
    return true
  } catch {
    // In a browser without custom formats, use the in-app copy.
    return false
  }
}

export async function attachCopyPreview(token: unknown, png: unknown) {
  if (typeof token !== 'string' || typeof png !== 'string') return false
  const latest = localStorage.getItem(lastCopy)
  if (latest !== token && latest !== 'marked:' + token) return false
  return markCopy(token, png)
}

export async function slideClipboardFormats(internal: { source: string }) {
  try {
    const items = await navigator.clipboard.read()
    const has = (type: string) => items.some((item) => item.types.includes(type))
    return {
      source:
        has(marker) || !localStorage.getItem(lastCopy)?.startsWith('marked:')
          ? internal.source
          : 'external',
      image: has('image/png'),
      text: has('text/plain'),
      html: has('text/html'),
    }
  } catch {
    return internal
  }
}

export async function readSlidePaste(only: unknown, internal: { kind: string }) {
  try {
    if (!only && internal.kind !== 'none' && !localStorage.getItem(lastCopy)?.startsWith('marked:'))
      return internal
    if (!navigator.clipboard?.read) {
      if (internal.kind !== 'none' || only === 'image') return internal
      const text = await navigator.clipboard?.readText()
      return text ? { kind: 'text', text } : internal
    }
    const items = await navigator.clipboard.read()
    if (!only && items.some((item) => item.types.includes(marker))) return internal
    const image = items.find((item) => item.types.includes('image/png'))
    if (image && only !== 'text') {
      const png = await image.getType('image/png')
      const base64 = await new Promise<string>((resolve, reject) => {
        const reader = new FileReader()
        reader.onload = () => resolve(String(reader.result).split(',')[1]!)
        reader.onerror = () => reject(reader.error)
        reader.readAsDataURL(png)
      })
      return { kind: 'image', base64, ext: 'png' }
    }
    const plain = items.find((item) => item.types.includes('text/plain'))
    if (plain && only !== 'image')
      return { kind: 'text', text: await (await plain.getType('text/plain')).text() }
  } catch {
    // Clipboard permission was declined. The internal clipboard still works.
  }
  return internal
}
