import { basename, dirname, join } from 'node:path'
import { mkdir } from 'node:fs/promises'
import { LAZY_MEDIA_SCHEME } from '@genoffice/docx-engine/lazy-media'
import { atomicWriteFile } from './atomic-write'
import { readLazyMedia } from './docx-lazy-media'

export async function inlineLazyMediaInHtml(
  html: string,
  read: (url: string) => Promise<{ body: Uint8Array; mime: string } | null>,
): Promise<string> {
  const pattern = new RegExp(`${LAZY_MEDIA_SCHEME}://[^"\\s<>]+`, 'g')
  const urls = [...new Set(html.match(pattern) ?? [])]
  const dataUrls = new Map<string, string>()
  for (const url of urls) {
    const media = await read(url)
    if (media) dataUrls.set(url, `data:${media.mime};base64,${Buffer.from(media.body).toString('base64')}`)
  }
  return html.replace(pattern, (url) => dataUrls.get(url) ?? url)
}

export async function writeMarkdownMedia(
  markdownPath: string,
  images: Array<{ name: string; src: string }>,
): Promise<number> {
  const directory = join(dirname(markdownPath), basename(markdownPath).replace(/\.md$/i, '') + '_files')
  let written = 0
  for (const image of images) {
    if (typeof image?.name !== 'string' || !/^image\d+\.\w+$/.test(image.name)) continue
    if (typeof image.src !== 'string') continue
    const data = /^data:image\/[\w.+-]+;base64,(.*)$/s.exec(image.src)
    const body = data ? Buffer.from(data[1], 'base64') : (await readLazyMedia(image.src).catch(() => null))?.body
    if (!body?.length) continue
    if (written === 0) await mkdir(directory, { recursive: true })
    await atomicWriteFile(join(directory, image.name), body)
    written++
  }
  return written
}
