import { readFile } from 'node:fs/promises'
import { basename, dirname, join, resolve } from 'node:path'
import type { ApiContext } from '@genoffice/api-contract'
import { deckExtension } from '@genoffice/api-contract'
import { readLegacyImportSkip, writeLegacyImportSkip } from '@genoffice/electron-utils/legacy-import-prefs'
import { convertPptToPptx, LegacyPptError } from '@genoffice/ppt2pptx'
import { convertOdpToPptx } from '@genoffice/odf2ooxml'
import { atomicWriteFile } from './atomic-write'
import { tm } from './slides-messages'
import { cfbKind } from './slides-cfb-sniff'

/** Confirm a lossy import, then open the converted copy under its own name. */
export async function preparePresentationForOpen(filePath: string, userDataDir: string, {dialog, signal}: ApiContext): Promise<string | null> {
  const extension = deckExtension(filePath)
  if (extension !== 'odp' && extension !== 'otp' && extension !== 'ppt') return filePath
  // a legacy .ppt rides the same flow as the ODF decks: confirm the lossy
  // import, pick the destination, convert, write atomically and open the copy
  const legacyPpt = extension === 'ppt'
  const detailKey = legacyPpt ? 'pptImportDetail' : 'odpImportDetail'
  const failedTitleKey = legacyPpt ? 'pptImportFailedTitle' : 'odpImportFailedTitle'
  const failedBodyKey = legacyPpt ? 'pptImportFailedBody' : 'odpImportFailedBody'
  const skipFormat = legacyPpt ? 'ppt' : 'odp'
  if (!dialog) return null
  const settingsPath = join(userDataDir, 'app-settings.json')
  if (!readLegacyImportSkip(settingsPath, skipFormat)) {
    const options = {
      type: 'warning' as const,
      message: tm('odpImportMsg', { ext: extension }),
      detail: tm(detailKey),
      buttons: [tm('odpImportConvertBtn'), tm('btnCancel')],
      defaultId: 0,
      cancelId: 1,
      noLink: true,
      checkboxLabel: tm('importSkipConfirm'),
    }
    const {response,checkboxChecked} = await dialog.showMessageBox(options)
    if (response !== 0) return null
    if (checkboxChecked) {
      try {
        writeLegacyImportSkip(settingsPath, skipFormat, true)
      } catch {
        /* unwritable settings: ask again next time */
      }
    }
  }
  const r = await dialog.showSaveDialog({
    defaultPath: join(dirname(filePath), basename(filePath).replace(/\.(odp|otp|ppt)$/i, '.pptx')),
    filters: [{ name: 'PowerPoint', extensions: ['pptx'] }],
  })
  if (r.canceled || !r.filePath || signal?.aborted || resolve(filePath) === resolve(r.filePath)) return null
  const target = /\.pptx$/i.test(r.filePath) ? r.filePath : r.filePath + '.pptx'
  try {
    const source = new Uint8Array(await readFile(filePath))
    const out = legacyPpt
      ? (await convertPptToPptx(source)).bytes
      : (await convertOdpToPptx(source)).pptx
    // atomic like the Docs and shell copies: a plain write leaves a truncated
    // .pptx where the user expects a deck if the process dies mid-write
    if (signal?.aborted) return null
    await atomicWriteFile(target, out)
  } catch (error) {
    const encrypted = error instanceof LegacyPptError && error.code === 'encrypted'
    const errorOptions = {
      type: 'error' as const,
      message: tm(encrypted ? 'encryptedPptxTitle' : failedTitleKey),
      detail: tm(encrypted ? 'encryptedPptxBody' : failedBodyKey),
    }
    await dialog.showMessageBox(errorOptions)
    return null
  }
  return target
}

/** A legacy or encrypted compound file can be mislabeled as a PPTX. */
export async function rejectCompoundPresentation(bytes: Uint8Array, context: ApiContext): Promise<boolean> {
  const kind = cfbKind(Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength))
  if (!kind) return false
  await context.dialog?.showMessageBox({
    type: 'warning',
    buttons: [tm('legacyPptOk')],
    message: tm(kind === 'encrypted' ? 'encryptedPptxTitle' : 'legacyPptTitle'),
    detail: tm(kind === 'encrypted' ? 'encryptedPptxBody' : 'legacyPptBody'),
  })
  return true
}
