import { readFile, stat } from 'node:fs/promises'
import { basename, dirname, join, resolve } from 'node:path'
import { docImportKindForPath, type ApiContext, type DocImportKind } from '@genoffice/api-contract'
import { readLegacyImportSkip, writeLegacyImportSkip } from '@genoffice/electron-utils/legacy-import-prefs'
import { getUiLang } from '@genoffice/i18n'
import { convertLegacyDocToDocx } from '@genoffice/doc2docx'
import { convertHwpToDocx } from '@genoffice/hwp2docx'
import { convertOdtToDocx } from '@genoffice/odf2ooxml'
import { tDocsHost } from '@genoffice/i18n/docs-host'
import { atomicWriteFile } from './atomic-write'

export const DOCX_MAX_BYTES = 512 * 1024 * 1024
const tm = (key: Parameters<typeof tDocsHost>[1], params?: Parameters<typeof tDocsHost>[2]) => tDocsHost(getUiLang(),key,params)

export async function confirmDocumentImport(filePath: string, importKind: DocImportKind, userDataDir: string, {dialog,signal}: ApiContext): Promise<boolean> {
  if (!dialog || signal?.aborted) return false
  const settingsPath = join(userDataDir, 'app-settings.json')
  const extension = filePath.toLowerCase().match(/\.([a-z0-9]+)$/)?.[1] ?? ''
  const isHwp = importKind === 'hwp'
  const word97 = importKind === 'word97'
  const skipKind = word97 ? 'word97' : isHwp ? 'hwp' : 'odt'
  if (readLegacyImportSkip(settingsPath, skipKind)) return true
  const options = {
    type: 'warning' as const,
    message: tm(word97 ? 'docImportMsg' : 'odtImportMsg', { ext: extension }),
    detail: tm(word97 ? 'docImportDetail' : isHwp ? 'hwpImportDetail' : 'odtImportDetail'),
    buttons: [tm(word97 ? 'docImportConvertBtn' : 'odtImportConvertBtn'), tm('btnCancel')],
    defaultId: 0,
    cancelId: 1,
    noLink: true,
    checkboxLabel: tm('importSkipConfirm'),
  }
  const {response,checkboxChecked} = await dialog.showMessageBox(options)
  if (signal?.aborted || response !== 0) return false
  if (checkboxChecked) {
    try {
      writeLegacyImportSkip(settingsPath, skipKind, true)
    } catch {
      /* unwritable settings: ask again next time */
    }
  }
  return true
}

/** Resolve a non-native document to a separate converted file before opening a session. */
export async function prepareDocumentForOpen(filePath: string, userDataDir: string, context: ApiContext): Promise<string | null> {
  const importKind = docImportKindForPath(filePath)
  if (!importKind) return filePath
  const {dialog, signal} = context
  if (!dialog || !await confirmDocumentImport(filePath, importKind, userDataDir, context)) return null
  const picked = await dialog.showSaveDialog({
    title: tm('dlgSaveAs'),
    defaultPath: join(dirname(filePath),basename(filePath).replace(/\.(odt|ott|hwpx?|doc|dot)$/i, '.docx')),
    filters: [{ name: tm('filterWord'), extensions: ['docx'] }],
  })
  if (picked.canceled || !picked.filePath || signal?.aborted || resolve(picked.filePath) === resolve(filePath)) return null
  const target = /\.docx$/i.test(picked.filePath) ? picked.filePath : picked.filePath + '.docx'
  const report = async(detail:string) => {
    await dialog.showMessageBox({type:'error',message:tm('dlgOpenDoc'),detail:basename(filePath)+': '+detail})
    return null
  }
  try {
    if ((await stat(filePath)).size > DOCX_MAX_BYTES) return report(tm('errTooLarge',{mb:DOCX_MAX_BYTES/1024/1024}))
    const source = new Uint8Array(await readFile(filePath))
    const result = importKind === 'word97' ? await convertLegacyDocToDocx(source)
        : importKind === 'hwp' ? await convertHwpToDocx(source) : await convertOdtToDocx(source)
    if (signal?.aborted) return null
    await atomicWriteFile(target, result.docx)
    return target
  } catch {
    if(signal?.aborted) return null
    return report(tm('errUnreadable'))
  }
}
