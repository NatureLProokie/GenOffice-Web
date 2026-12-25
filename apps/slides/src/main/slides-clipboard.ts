import { clipboard, nativeImage } from 'electron'
import type { ApiContext } from '@genoffice/api-contract'

export const slidesClipboard: NonNullable<ApiContext['clipboard']> = {
  availableFormats: () => clipboard.availableFormats(),
  readText: () => clipboard.readText(),
  readBuffer: (format) => new Uint8Array(clipboard.readBuffer(format)),
  readImagePng: () => {
    const image = clipboard.readImage()
    return image.isEmpty() ? null : new Uint8Array(image.toPNG())
  },
  hasElementMarker: (token) => {
    const format = 'io.genoffice.slides.elements'
    try {
      if (clipboard.readBuffer(format).equals(Buffer.from(token))) return true
      return clipboard
        .readHTML()
        .includes('data-genoffice-slides-elements="' + encodeURIComponent(token) + '"')
    } catch {
      return false
    }
  },
  writeBuffer: (format, bytes) => clipboard.writeBuffer(format, Buffer.from(bytes)),
  writePngWithElementMarker: (token, bytes) => {
    try {
      const format = 'io.genoffice.slides.elements'
      const matches =
        clipboard.readBuffer(format).equals(Buffer.from(token)) ||
        clipboard
          .readHTML()
          .includes('data-genoffice-slides-elements="' + encodeURIComponent(token) + '"')
      if (!matches) return false
      const image = nativeImage.createFromBuffer(Buffer.from(bytes))
      if (image.isEmpty()) return false
      const html =
        '<img src="data:image/png;base64,' +
        image.toPNG().toString('base64') +
        '" data-genoffice-slides-elements="' +
        encodeURIComponent(token) +
        '">'
      clipboard.write({ image, html })
      return true
    } catch {
      return false
    }
  },
}
