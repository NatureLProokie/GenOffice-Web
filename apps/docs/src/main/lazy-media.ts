import { protocol } from 'electron'
import { DOCX_MEDIA_SCHEME_PRIVILEGE } from '@genoffice/electron-utils'
import { LAZY_MEDIA_SCHEME } from '@genoffice/docx-engine/lazy-media'
import {
  adoptLazyMediaHashes as adoptSharedLazyMediaHashes,
  forgetLazyMediaOwner as forgetSharedLazyMediaOwner,
  materializeLazyDocx,
  moveLazyMediaSource,
  openLazyDocx as openSharedLazyDocx,
  pointLazyMediaAt as pointSharedLazyMediaAt,
  readLazyMedia,
} from '@genoffice/backend-core/docx-lazy-media'
import { takeHandoff } from './byte-handoff'

/** Electron WebContents ids share the same owner key as the core adapter. */
const electronOwner = (wcId: number): string => `electron:${wcId}`

export const openLazyDocx = (filePath: string, wcId: number) =>
  openSharedLazyDocx(filePath, electronOwner(wcId))
export const adoptLazyMediaHashes = (bytes: Buffer, filePath: string, wcId: number) =>
  adoptSharedLazyMediaHashes(bytes, filePath, electronOwner(wcId))
export const forgetLazyMediaOwner = (wcId: number) =>
  forgetSharedLazyMediaOwner(electronOwner(wcId))
export const pointLazyMediaAt = (
  hashes: Set<string>,
  filePath: string,
  wcId: number,
  plain?: Buffer,
) => pointSharedLazyMediaAt(hashes, filePath, electronOwner(wcId), plain)

export { materializeLazyDocx, moveLazyMediaSource, readLazyMedia }

/** Electron protocol adapter for the shared lazy DOCX media service. */
export function registerLazyMediaProtocol(): void {
  if (DOCX_MEDIA_SCHEME_PRIVILEGE.scheme !== LAZY_MEDIA_SCHEME) {
    throw new Error('lazy media scheme privilege registered under another name')
  }
  if (protocol.isProtocolHandled(LAZY_MEDIA_SCHEME)) return
  protocol.handle(LAZY_MEDIA_SCHEME, async (request) => {
    const handed = takeHandoff(request.url)
    if (handed) {
      return new Response(new Uint8Array(handed), {
        headers: {
          'Content-Type': 'application/octet-stream',
          'Content-Length': String(handed.byteLength),
          'Access-Control-Allow-Origin': '*',
        },
      })
    }
    const media = await readLazyMedia(request.url)
    if (!media) return new Response(null, { status: 404 })
    return new Response(new Uint8Array(media.body), {
      headers: { 'Content-Type': media.mime, 'Access-Control-Allow-Origin': '*' },
    })
  })
}
