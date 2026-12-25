import { existsSync } from 'node:fs'
import { readFile, writeFile } from 'node:fs/promises'
import { basename, dirname, extname, join, relative, resolve } from 'node:path'
import { pathToFileURL } from 'node:url'
import {
  BrowserWindow,
  WebContentsView,
  app,
  dialog,
  ipcMain,
  net,
  protocol,
  shell,
} from 'electron'
import type { WebContents } from 'electron'
import { BackendCore } from '@genoffice/backend-core/core'
import { createLibraryStore } from '@genoffice/backend-core/library'
import { registerMarkdownRuntimeService } from '@genoffice/backend-core/markdown-runtime-service'
import type { LibraryStore } from '@genoffice/backend-core/library'
import { attachElectronBackend } from '@genoffice/backend-adapter-electron'
import {
  MAX_REMOTE_IMAGE_BYTES,
  configuredDefaultSaveDir,
  fetchRemoteImage,
  readBodyCapped,
  saveImageFromUrl,
  contextMenuLabels,
  installContextMenu,
  installNavigationGuard,
  isHeadlessMode,
  safeExternalUrl,
  showOpenDialogWithMemory,
  showSaveDialogWithMemory,
  installRendererProtocol,
  registerRendererScheme,
  rendererUrl,
} from '@genoffice/electron-utils'
import { createI18n, getUiLang } from '@genoffice/i18n'
import { generateImageTool, documentMediaRoots } from '@genoffice/ai-search'
import { ImageExportSessions } from './image-export'
import { printMarkdownPdf } from './print-pdf'
import { atomicWriteFile } from './atomic-write'
import {
  createDocumentDiskWatcher,
  type DocumentDiskWatcher,
} from '@genoffice/electron-utils/disk-watch'
import {
  copyImageIntoOwnedAssets,
  discardPendingOwnedAssets,
  extractMarkdownImageSources,
  isInDocDir,
  pendingOwnedAssetsForDocument,
  prepareAssetsForSaveAs,
  reconcileOwnedAssets,
  renameOwnedAssetDocument,
  resolveSafeRelativeImagePath,
  resolveSafeVaultImagePath,
  resolveSourcePendingAfterSaveAs,
  rollbackPreparedSaveAsAssets,
  writeImageIntoOwnedAssets,
} from './asset-lifecycle'
import { createMarkdownConversionSession, writeMarkdownConversion } from './conversion-lifecycle'
import { normalizeMarkdownTheme, type MarkdownTheme } from '../shared/markdown-theme'
import {
  normalizeMarkdownPageSize,
  sheetFromRequest,
  type MarkdownPageSize,
} from '../shared/markdown-page'
import { MARKDOWN_CHANNELS, MAX_PASTED_IMAGE_BYTES } from '../shared/ipc'
import { fromRemoteImageUrl } from '../shared/remote-image-url'
import type {
  ImageHostConfig,
  WikiBacklink,
  WikiCreateNoteRequest,
  WikiCreateNoteResult,
  WikiGraph,
  WikiHeadEntry,
  WikiHeadsRequest,
  WikiLinkResolveRequest,
  WikiLinkResolved,
  WikiNoteEntry,
} from '../shared/ipc'
import { nodeFs, resolveWikiLinks } from './wiki-resolve'
import { listWikiNotes } from './wiki-notes'
import { createWikiNote } from './wiki-create'
import { wikiHeads } from './wiki-heads'
import { nodeVaultFs, warmWikiIndex, wikiBacklinks, wikiGraph, wikiTags } from './wiki-index'
import { rememberWikiFragment, takeWikiFragment } from './wiki-fragment'
import { isImageHostUsable, normalizeImageHostConfig, uploadImageToHost } from './image-host'
import {
  EXPORT_IMAGE_EXTS,
  EXPORT_IMAGE_MIME_BY_EXT,
  remoteExportImageMime,
  type ExportImageMime,
} from '../shared/export-image-mime'
import type {
  ExportDocxRequest,
  ExportFormat,
  ExportPdfRequest,
  ImageExportPreparation,
  ExportResult,
  ImageData,
  SaveMarkdownRequest,
  SaveMarkdownResult,
  SaveMode,
} from '../shared/ipc'

const tDlg = createI18n({
  zh: {
    dlgSaveTitle: '保存 Markdown 文档',
    filterMarkdown: '文本文件 (Markdown, TXT, JSON)',
    dlgPickImage: '选择图片',
    dlgSaveImage: '保存图片',
    filterImages: '图片',
    untitledFile: '未命名文档',
    closeUnsavedMsg: '此文档有未保存的更改。',
    closeUnsavedDetail: '关闭前是否保存？',
    btnSave: '保存',
    btnDontSave: '不保存',
    btnCancel: '取消',
  },
  en: {
    dlgSaveTitle: 'Save Markdown Document',
    filterMarkdown: 'Text Files (Markdown, TXT, JSON)',
    dlgPickImage: 'Choose an Image',
    dlgSaveImage: 'Save Image',
    filterImages: 'Images',
    untitledFile: 'Untitled',
    closeUnsavedMsg: 'This document has unsaved changes.',
    closeUnsavedDetail: 'Do you want to save them before closing?',
    btnSave: 'Save',
    btnDontSave: "Don't Save",
    btnCancel: 'Cancel',
  },
  vi: {
    dlgSaveTitle: 'Lưu tài liệu Markdown',
    filterMarkdown: 'Tệp văn bản (Markdown, TXT, JSON)',
    dlgPickImage: 'Chọn một hình ảnh',
    dlgSaveImage: 'Lưu hình ảnh',
    filterImages: 'Hình ảnh',
    untitledFile: 'Không có tiêu đề',
    closeUnsavedMsg: 'Tài liệu này có những thay đổi chưa được lưu.',
    closeUnsavedDetail: 'Bạn có muốn lưu các thay đổi trước khi đóng không?',
    btnSave: 'Lưu',
    btnDontSave: 'Không lưu',
    btnCancel: 'Hủy',
  },
  tr: {
    dlgSaveTitle: 'Markdown belgesini kaydet',
    filterMarkdown: 'Metin dosyaları (Markdown, TXT, JSON)',
    dlgPickImage: 'Bir görsel seçin',
    dlgSaveImage: 'Görseli kaydet',
    filterImages: 'Görseller',
    untitledFile: 'Adsız',
    closeUnsavedMsg: 'Bu belge kaydedilmemiş değişiklikler içeriyor.',
    closeUnsavedDetail: 'Kapatmadan önce değişiklikleri kaydetmek istiyor musunuz?',
    btnSave: 'Kaydet',
    btnDontSave: 'Kaydetme',
    btnCancel: 'İptal',
  },
  hu: {
    dlgSaveTitle: 'Markdown-dokumentum mentése',
    filterMarkdown: 'Szövegfájlok (Markdown, TXT, JSON)',
    dlgPickImage: 'Kép kiválasztása',
    dlgSaveImage: 'Kép mentése',
    filterImages: 'Képek',
    untitledFile: 'Névtelen',
    closeUnsavedMsg: 'A dokumentum mentetlen módosításokat tartalmaz.',
    closeUnsavedDetail: 'Mented a módosításokat bezárás előtt?',
    btnSave: 'Mentés',
    btnDontSave: 'Ne mentsd',
    btnCancel: 'Mégse',
  },
  ja: {
    dlgSaveTitle: 'Markdown ドキュメントを保存',
    filterMarkdown: 'テキストファイル (Markdown, TXT, JSON)',
    dlgPickImage: '画像を選択',
    dlgSaveImage: '画像を保存',
    filterImages: '画像',
    untitledFile: '無題',
    closeUnsavedMsg: 'このドキュメントに未保存の変更があります。',
    closeUnsavedDetail: '閉じる前に保存しますか？',
    btnSave: '保存',
    btnDontSave: '保存しない',
    btnCancel: 'キャンセル',
  },
  ko: {
    dlgSaveTitle: 'Markdown 문서 저장',
    filterMarkdown: '텍스트 파일 (Markdown, TXT, JSON)',
    dlgPickImage: '이미지 선택',
    dlgSaveImage: '이미지 저장',
    filterImages: '이미지',
    untitledFile: '제목 없음',
    closeUnsavedMsg: '이 문서에 저장하지 않은 변경 사항이 있습니다.',
    closeUnsavedDetail: '닫기 전에 저장하시겠습니까?',
    btnSave: '저장',
    btnDontSave: '저장 안 함',
    btnCancel: '취소',
  },
  fr: {
    dlgSaveTitle: 'Enregistrer le document Markdown',
    filterMarkdown: 'Fichiers texte (Markdown, TXT, JSON)',
    dlgPickImage: 'Choisir une image',
    dlgSaveImage: "Enregistrer l'image",
    filterImages: 'Images',
    untitledFile: 'Sans titre',
    closeUnsavedMsg: 'Ce document contient des modifications non enregistrées.',
    closeUnsavedDetail: 'Voulez-vous les enregistrer avant de fermer ?',
    btnSave: 'Enregistrer',
    btnDontSave: 'Ne pas enregistrer',
    btnCancel: 'Annuler',
  },
  de: {
    dlgSaveTitle: 'Markdown-Dokument speichern',
    filterMarkdown: 'Textdateien (Markdown, TXT, JSON)',
    dlgPickImage: 'Bild auswählen',
    dlgSaveImage: 'Bild speichern',
    filterImages: 'Bilder',
    untitledFile: 'Unbenannt',
    closeUnsavedMsg: 'Dieses Dokument enthält ungespeicherte Änderungen.',
    closeUnsavedDetail: 'Vor dem Schließen speichern?',
    btnSave: 'Speichern',
    btnDontSave: 'Nicht speichern',
    btnCancel: 'Abbrechen',
  },
  es: {
    dlgSaveTitle: 'Guardar documento Markdown',
    filterMarkdown: 'Archivos de texto (Markdown, TXT, JSON)',
    dlgPickImage: 'Elegir imagen',
    dlgSaveImage: 'Guardar imagen',
    filterImages: 'Imágenes',
    untitledFile: 'Sin título',
    closeUnsavedMsg: 'Este documento tiene cambios sin guardar.',
    closeUnsavedDetail: '¿Quieres guardarlos antes de cerrar?',
    btnSave: 'Guardar',
    btnDontSave: 'No guardar',
    btnCancel: 'Cancelar',
  },
  th: {
    dlgSaveTitle: 'บันทึกเอกสาร Markdown',
    filterMarkdown: 'ไฟล์ข้อความ (Markdown, TXT, JSON)',
    dlgPickImage: 'เลือกรูปภาพ',
    dlgSaveImage: 'บันทึกรูปภาพ',
    filterImages: 'รูปภาพ',
    untitledFile: 'ไม่มีชื่อ',
    closeUnsavedMsg: 'เอกสารนี้มีการเปลี่ยนแปลงที่ยังไม่ได้บันทึก',
    closeUnsavedDetail: 'ต้องการบันทึกก่อนปิดหรือไม่?',
    btnSave: 'บันทึก',
    btnDontSave: 'ไม่บันทึก',
    btnCancel: 'ยกเลิก',
  },
  id: {
    dlgSaveTitle: 'Simpan dokumen Markdown',
    filterMarkdown: 'File teks (Markdown, TXT, JSON)',
    dlgPickImage: 'Pilih gambar',
    dlgSaveImage: 'Simpan Gambar',
    filterImages: 'Gambar',
    untitledFile: 'Tanpa judul',
    closeUnsavedMsg: 'Dokumen ini memiliki perubahan yang belum disimpan.',
    closeUnsavedDetail: 'Simpan sebelum menutup?',
    btnSave: 'Simpan',
    btnDontSave: 'Jangan Simpan',
    btnCancel: 'Batal',
  },
  ru: {
    dlgSaveTitle: 'Сохранить документ Markdown',
    filterMarkdown: 'Текстовые файлы (Markdown, TXT, JSON)',
    dlgPickImage: 'Выберите изображение',
    dlgSaveImage: 'Сохранить изображение',
    filterImages: 'Изображения',
    untitledFile: 'Без названия',
    closeUnsavedMsg: 'В этом документе есть несохранённые изменения.',
    closeUnsavedDetail: 'Сохранить их перед закрытием?',
    btnSave: 'Сохранить',
    btnDontSave: 'Не сохранять',
    btnCancel: 'Отмена',
  },
  ar: {
    dlgSaveTitle: 'حفظ مستند Markdown',
    filterMarkdown: 'ملفات نصية (Markdown, TXT, JSON)',
    dlgPickImage: 'اختر صورة',
    dlgSaveImage: 'حفظ الصورة',
    filterImages: 'صور',
    untitledFile: 'بدون عنوان',
    closeUnsavedMsg: 'يحتوي هذا المستند على تغييرات غير محفوظة.',
    closeUnsavedDetail: 'هل تريد حفظها قبل الإغلاق؟',
    btnSave: 'حفظ',
    btnDontSave: 'عدم الحفظ',
    btnCancel: 'إلغاء',
  },
  pt: {
    dlgSaveTitle: 'Salvar documento Markdown',
    filterMarkdown: 'Arquivos de texto (Markdown, TXT, JSON)',
    dlgPickImage: 'Escolher imagem',
    dlgSaveImage: 'Salvar imagem',
    filterImages: 'Imagens',
    untitledFile: 'Sem título',
    closeUnsavedMsg: 'Este documento tem alterações não salvas.',
    closeUnsavedDetail: 'Deseja salvá-las antes de fechar?',
    btnSave: 'Salvar',
    btnDontSave: 'Não Salvar',
    btnCancel: 'Cancelar',
  },
  it: {
    dlgSaveTitle: 'Salva documento Markdown',
    filterMarkdown: 'File di testo (Markdown, TXT, JSON)',
    dlgPickImage: 'Scegli immagine',
    dlgSaveImage: 'Salva immagine',
    filterImages: 'Immagini',
    untitledFile: 'Senza titolo',
    closeUnsavedMsg: 'Questo documento contiene modifiche non salvate.',
    closeUnsavedDetail: 'Vuoi salvarle prima di chiudere?',
    btnSave: 'Salva',
    btnDontSave: 'Non salvare',
    btnCancel: 'Annulla',
  },
  pl: {
    dlgSaveTitle: 'Zapisz dokument Markdown',
    filterMarkdown: 'Pliki tekstowe (Markdown, TXT, JSON)',
    dlgPickImage: 'Wybierz obraz',
    dlgSaveImage: 'Zapisz obraz',
    filterImages: 'Obrazy',
    untitledFile: 'Bez tytułu',
    closeUnsavedMsg: 'Ten dokument ma niezapisane zmiany.',
    closeUnsavedDetail: 'Czy zapisać je przed zamknięciem?',
    btnSave: 'Zapisz',
    btnDontSave: 'Nie zapisuj',
    btnCancel: 'Anuluj',
  },
  cs: {
    dlgSaveTitle: 'Uložit dokument Markdown',
    filterMarkdown: 'Textové soubory (Markdown, TXT, JSON)',
    dlgPickImage: 'Vyberte obrázek',
    dlgSaveImage: 'Uložit obrázek',
    filterImages: 'Obrázky',
    untitledFile: 'Bez názvu',
    closeUnsavedMsg: 'Tento dokument má neuložené změny.',
    closeUnsavedDetail: 'Chcete je před zavřením uložit?',
    btnSave: 'Uložit',
    btnDontSave: 'Neukládat',
    btnCancel: 'Zrušit',
  },
  nl: {
    dlgSaveTitle: 'Markdown-document opslaan',
    filterMarkdown: 'Tekstbestanden (Markdown, TXT, JSON)',
    dlgPickImage: 'Kies een afbeelding',
    dlgSaveImage: 'Afbeelding opslaan',
    filterImages: 'Afbeeldingen',
    untitledFile: 'Naamloos',
    closeUnsavedMsg: 'Dit document bevat niet-opgeslagen wijzigingen.',
    closeUnsavedDetail: 'Wilt u ze opslaan voordat u sluit?',
    btnSave: 'Opslaan',
    btnDontSave: 'Niet opslaan',
    btnCancel: 'Annuleren',
  },
  ms: {
    dlgSaveTitle: 'Simpan dokumen Markdown',
    filterMarkdown: 'Fail teks (Markdown, TXT, JSON)',
    dlgPickImage: 'Pilih imej',
    dlgSaveImage: 'Simpan Imej',
    filterImages: 'Imej',
    untitledFile: 'Tanpa tajuk',
    closeUnsavedMsg: 'Dokumen ini mempunyai perubahan yang belum disimpan.',
    closeUnsavedDetail: 'Simpan sebelum menutup?',
    btnSave: 'Simpan',
    btnDontSave: 'Jangan Simpan',
    btnCancel: 'Batal',
  },
  he: {
    dlgSaveTitle: 'שמירת מסמך Markdown',
    filterMarkdown: 'קובצי טקסט (Markdown, TXT, JSON)',
    dlgPickImage: 'בחרו תמונה',
    dlgSaveImage: 'שמור תמונה',
    filterImages: 'תמונות',
    untitledFile: 'ללא שם',
    closeUnsavedMsg: 'במסמך הזה יש שינויים שלא נשמרו.',
    closeUnsavedDetail: 'האם לשמור אותם לפני הסגירה?',
    btnSave: 'שמירה',
    btnDontSave: 'אל תשמור',
    btnCancel: 'ביטול',
  },
  hi: {
    dlgSaveTitle: 'Markdown दस्तावेज़ सहेजें',
    filterMarkdown: 'पाठ फ़ाइलें (Markdown, TXT, JSON)',
    dlgPickImage: 'छवि चुनें',
    dlgSaveImage: 'छवि सहेजें',
    filterImages: 'छवियाँ',
    untitledFile: 'शीर्षकहीन',
    closeUnsavedMsg: 'इस दस्तावेज़ में सहेजे नहीं गए परिवर्तन हैं।',
    closeUnsavedDetail: 'क्या बंद करने से पहले उन्हें सहेजना चाहते हैं?',
    btnSave: 'सहेजें',
    btnDontSave: 'न सहेजें',
    btnCancel: 'रद्द करें',
  },
  'zh-TW': {
    dlgSaveTitle: '儲存 Markdown 文件',
    filterMarkdown: '文字檔 (Markdown, TXT, JSON)',
    dlgPickImage: '選擇圖片',
    dlgSaveImage: '儲存圖片',
    filterImages: '圖片',
    untitledFile: '未命名文件',
    closeUnsavedMsg: '此文件有未儲存的變更。',
    closeUnsavedDetail: '關閉前是否儲存？',
    btnSave: '儲存',
    btnDontSave: '不儲存',
    btnCancel: '取消',
  },
})
type DlgKey =
  | 'dlgSaveTitle'
  | 'filterMarkdown'
  | 'dlgPickImage'
  | 'dlgSaveImage'
  | 'filterImages'
  | 'untitledFile'
  | 'closeUnsavedMsg'
  | 'closeUnsavedDetail'
  | 'btnSave'
  | 'btnDontSave'
  | 'btnCancel'
const tm = (key: DlgKey) => tDlg(getUiLang(), key)

interface RuntimePaths {
  preloadPath: string
  rendererUrl?: string
  rendererFile?: string
  /** Shell router used to open exported PDFs in a new GenOffice tab. */
  openGeneratedPath?: (path: string) => boolean
}

let runtime: RuntimePaths = { preloadPath: '' }

export function configureMarkdownRuntime(paths: RuntimePaths): void {
  runtime = paths
}

/** After a successful Markdown → PDF export: open the file in a PDF tab (shell)
 * or reveal it in the folder (standalone). Tab-opening failure must not
 * report the export itself as failed — the file is already persisted. */
function openExportedPdf(path: string): void {
  // Headless export must stay silent: no tab, no Finder window.
  if (isHeadlessMode()) return
  try {
    if (runtime.openGeneratedPath?.(path)) return
  } catch (err) {
    console.warn('[markdown] Failed to open exported PDF:', err)
  }
  shell.showItemInFolder(path)
}

/** Open path per view, queued at tab creation; the renderer consumes it after mount.
 * Kept until the view is destroyed so a reload (View > Reload) consumes it again. */
const openPathByWc = new Map<number, string>()
/** File paths granted to each view — readFile/save only allow these */
const allowedByWc = new Map<number, Set<string>>()
/** Current save target per view; absent = untitled document */
const savePathByWc = new Map<number, string>()
const diskWatcherByWc = new Map<number, DocumentDiskWatcher>()
/** Unsaved-changes flags mirrored from the renderer; drives the save prompt before closing a tab/window */
const dirtyByWc = new Set<number>()
const closeSaveWaiters = new Map<number, (ok: boolean) => void>()
/** Resolvers for menu-triggered saves, resolved when the renderer's save invoke completes */
const saveWaiters = new Map<number, (ok: boolean) => void>()
/** Resolvers for MCP reads of the live document text, resolved by the renderer's reply */
const readTextWaiters = new Map<number, (result: { text: string } | { error: string }) => void>()
/** one read per tab at a time: concurrent callers share this promise */
const readTextInFlight = new Map<number, Promise<string>>()
const vaultFs = nodeFs()

/** Fired after a save lands on a NEW path (untitled first save / Save As) — the shell syncs tab title, recents, projects */
let fileSavedHook: ((wc: WebContents, path: string) => void) | null = null

export function setMarkdownFileSavedHook(hook: (wc: WebContents, path: string) => void): void {
  fileSavedHook = hook
}

/** Fired after a "convert & open in Docs" export — the shell routes the new .docx to a docs tab */
let docxExportedHook: ((path: string) => void) | null = null
/** One marked cache session per app process. Old crash leftovers are removed after seven days. */
let conversionSessionPromise: Promise<string> | null = null

export function setMarkdownDocxExportedHook(hook: (path: string) => void): void {
  docxExportedHook = hook
}

/** Shell menu export entry: ask the renderer to serialize and run the export flow */
export function sendMarkdownExportRequest(contents: WebContents, format: ExportFormat): void {
  if (!contents.isDestroyed()) contents.send(MARKDOWN_CHANNELS.exportRequest, format)
}

/** Shell menu Print: ask the renderer to build the print HTML and open the system dialog */
export function sendMarkdownPrintRequest(contents: WebContents): void {
  if (!contents.isDestroyed()) contents.send(MARKDOWN_CHANNELS.printRequest)
}

export function markdownIsDirty(webContentsId: number): boolean {
  return dirtyByWc.has(webContentsId)
}

export function markdownFilePath(webContentsId: number): string | undefined {
  return savePathByWc.get(webContentsId)
}

/** The file was renamed on disk — re-grant the new path and tell the renderer */
export function markdownFileRenamed(contents: WebContents, oldPath: string, newPath: string): void {
  const wcId = contents.id
  if (savePathByWc.get(wcId) === oldPath) savePathByWc.set(wcId, newPath)
  if (openPathByWc.get(wcId) === oldPath) openPathByWc.set(wcId, newPath)
  const allowed = allowedByWc.get(wcId)
  if (allowed?.has(oldPath)) allowed.add(newPath)
  if (savePathByWc.get(wcId) === newPath) void diskWatcherByWc.get(wcId)?.watch(newPath)
  void renameOwnedAssetDocument(oldPath, newPath).catch((error) => {
    console.warn('[markdown] asset manifest rename sync failed:', error)
  })
  if (!contents.isDestroyed()) contents.send(MARKDOWN_CHANNELS.fileRenamed, newPath)
}

/**
 * Close guard: true means proceed with closing. Clean → true; dirty →
 * Save / Don't Save / Cancel. On Save, ask the renderer to serialize + write
 * and await the result; a canceled untitled-save dialog keeps the tab open.
 */
export async function requestMarkdownClose(
  contents: WebContents,
  parent?: BrowserWindow | null,
): Promise<boolean> {
  if (!dirtyByWc.has(contents.id) || contents.isDestroyed()) return true
  const options = {
    type: 'warning' as const,
    message: tm('closeUnsavedMsg'),
    detail: tm('closeUnsavedDetail'),
    buttons: [tm('btnSave'), tm('btnDontSave'), tm('btnCancel')],
    defaultId: 0,
    cancelId: 2,
    noLink: true,
  }
  const { response } =
    parent && !parent.isDestroyed()
      ? await dialog.showMessageBox(parent, options)
      : await dialog.showMessageBox(options)
  if (response === 2) return false
  if (response === 1) {
    const documentPath = savePathByWc.get(contents.id)
    if (documentPath) {
      const discarded = await discardPendingOwnedAssets(documentPath)
      if (discarded.errors.length > 0) {
        console.warn('[markdown] pending asset discard incomplete:', discarded.errors)
      }
    }
    return true
  }
  return new Promise<boolean>((resolve) => {
    const timer = setTimeout(() => {
      closeSaveWaiters.delete(contents.id)
      resolve(false)
    }, 120_000)
    closeSaveWaiters.set(contents.id, (ok) => {
      clearTimeout(timer)
      resolve(ok)
    })
    contents.send(MARKDOWN_CHANNELS.closeSaveRequest)
  })
}

/**
 * Drop assets staged next to the document but never written into it — the MCP
 * "discard unsaved changes" path, same cleanup the interactive close prompt
 * runs when the user picks "Don't Save".
 */
export async function markdownDiscardPendingAssets(contents: WebContents): Promise<void> {
  const documentPath = savePathByWc.get(contents.id)
  if (!documentPath) return
  const discarded = await discardPendingOwnedAssets(documentPath)
  if (discarded.errors.length > 0) {
    console.warn('[markdown] pending asset discard incomplete:', discarded.errors)
  }
}

/** Menu Save / Save As: ask the renderer to serialize and save; clean views resolve true immediately on plain save */
export function requestMarkdownSave(contents: WebContents, mode: SaveMode): Promise<boolean> {
  if (contents.isDestroyed()) return Promise.resolve(false)
  if (mode === 'save' && !dirtyByWc.has(contents.id) && savePathByWc.has(contents.id)) {
    return Promise.resolve(true)
  }
  return new Promise<boolean>((resolve) => {
    const timer = setTimeout(() => {
      saveWaiters.delete(contents.id)
      resolve(false)
    }, 120_000)
    saveWaiters.set(contents.id, (ok) => {
      clearTimeout(timer)
      resolve(ok)
    })
    contents.send(MARKDOWN_CHANNELS.saveRequest, mode)
  })
}

/**
 * Read the live document text for an MCP `open_documents` read. Unlike reading
 * the file from disk this includes unsaved edits, which is the whole point of
 * reading an *open* document.
 *
 * Concurrent reads of the same tab share one request: the waiter slot below
 * holds a single resolver, so a second in-flight read would overwrite the first
 * and strand it until its 30s timeout (the same trap the docs close-state query
 * guards against).
 */
export function markdownReadText(contents: WebContents): Promise<string> {
  if (contents.isDestroyed()) return Promise.reject(new Error('the document is no longer open'))
  const wcId = contents.id
  const inFlight = readTextInFlight.get(wcId)
  if (inFlight) return inFlight
  const request = new Promise<string>((resolve, reject) => {
    // The renderer registers its listener while mounting, which can land after
    // the tab appears; a request sent before that is dropped silently. Re-send
    // on an interval until the renderer answers, the way the shell's own
    // control channel polls for a not-yet-ready editor.
    let settled = false
    const settle = (finish: () => void): void => {
      if (settled) return
      settled = true
      clearInterval(retry)
      clearTimeout(timer)
      readTextWaiters.delete(wcId)
      readTextInFlight.delete(wcId)
      finish()
    }
    const retry = setInterval(() => {
      if (contents.isDestroyed()) {
        settle(() => reject(new Error('the document is no longer open')))
        return
      }
      contents.send(MARKDOWN_CHANNELS.readTextRequest)
    }, 250)
    const timer = setTimeout(
      () => settle(() => reject(new Error('timed out reading the document'))),
      30_000,
    )
    readTextWaiters.set(wcId, (result) => {
      settle(() => {
        if ('text' in result) resolve(result.text)
        else reject(new Error(result.error))
      })
    })
    contents.send(MARKDOWN_CHANNELS.readTextRequest)
  })
  readTextInFlight.set(wcId, request)
  return request
}

/**
 * Save the live document to `filePath` with no dialog — the MCP close path
 * ("save before closing") and any agent that needs a silent write. Pointing the
 * view's save target at `filePath` first keeps `resolveSaveTarget` from ever
 * opening the save dialog, so the renderer's normal save (assets, manifest and
 * rewrite handling included) runs unattended.
 */
export function markdownSaveToPath(contents: WebContents, filePath: string): Promise<void> {
  if (contents.isDestroyed()) return Promise.reject(new Error('the document is no longer open'))
  const wcId = contents.id
  const previousPath = savePathByWc.get(wcId)
  const previousOpenPath = openPathByWc.get(wcId)
  savePathByWc.set(wcId, filePath)
  const allowed = allowedByWc.get(wcId) ?? new Set<string>()
  allowed.add(filePath)
  allowedByWc.set(wcId, allowed)
  return new Promise<void>((resolve, reject) => {
    const restore = (): void => {
      if (previousPath === undefined) savePathByWc.delete(wcId)
      else savePathByWc.set(wcId, previousPath)
      if (previousOpenPath === undefined) openPathByWc.delete(wcId)
      else openPathByWc.set(wcId, previousOpenPath)
    }
    const timer = setTimeout(() => {
      saveWaiters.delete(wcId)
      restore()
      reject(new Error('timed out saving the document'))
    }, 120_000)
    saveWaiters.set(wcId, (ok) => {
      clearTimeout(timer)
      if (ok) resolve()
      else {
        restore()
        reject(new Error('could not save the document'))
      }
    })
    contents.send(MARKDOWN_CHANNELS.saveRequest, 'save')
  })
}

const DISPLAY_IMAGE_EXTS = new Set(Object.keys(EXPORT_IMAGE_MIME_BY_EXT))

/**
 * Serves authored image paths to the editor DOM. A plain file:// <img> URL is
 * blocked whenever the renderer page is served over http (dev server), so the
 * renderer resolves images to md-asset:// instead. Only image files inside an
 * open document's directory are served.
 */
function registerImageProtocol(): void {
  protocol.handle('md-asset', (request) => serveMarkdownAsset(request.url))

  protocol.handle('md-remote', (request) => serveMarkdownRemoteAsset(request.url))
}

export async function serveMarkdownRemoteAsset(requestUrl: string): Promise<Response> {
  const url = fromRemoteImageUrl(requestUrl)
  if (!url) return new Response(null, { status: 400 })
  const image = await markdownBackend?.invoke('markdown:read-remote-image', url) as ImageData | null
  if (!image) return new Response(null, { status: 404 })
  return new Response(Buffer.from(image.base64, 'base64'), {
    headers: { 'content-type': image.mime, 'x-content-type-options': 'nosniff' },
  })
}

/** the md-asset handler body, shared by the Electron protocol route and the
 *  web server's /__mdasset:// route (browser pages cannot fetch the scheme) */
export async function serveMarkdownAsset(requestUrl: string): Promise<Response> {
  let target: string
  try {
    target = decodeURIComponent(new URL(requestUrl).pathname)
  } catch {
    return new Response(null, { status: 400 })
  }
  if (/^\/[a-zA-Z]:\//.test(target)) target = target.slice(1)
  const asset = await markdownBackend?.invoke('markdown:read-asset', target) as
    { bytes: Uint8Array; mime: string } | null | undefined
  return asset
    ? new Response(Buffer.from(asset.bytes), { headers: { 'content-type': asset.mime } })
    : new Response(null, { status: 403 })
}
let markdownBackend: BackendCore | undefined

export function configureMarkdownBackend(core: BackendCore, library: LibraryStore): void {
  markdownBackend = core
  registerMarkdownRuntimeService(core, {
    library,
    userDataDir: app.getPath('userData'),
    defaultSaveDir: () => configuredDefaultSaveDir(app),
    openedPaths: () => new Set([...openPathByWc.values(), ...savePathByWc.values()]),
    currentPath: (context) => context.transport === 'electron' && typeof context.senderId === 'number'
      ? savePathByWc.get(context.senderId) ?? openPathByWc.get(context.senderId) ?? null
      : undefined,
    canReadPath: (context, path) => context.transport !== 'electron' ||
      typeof context.senderId === 'number' && allowedByWc.get(context.senderId)?.has(path) === true,
    diskWatcher: (context) => context.transport === 'electron' && typeof context.senderId === 'number'
      ? diskWatcherByWc.get(context.senderId) : undefined,
    consumeHeadlessExport: (context) => {
      if (context.transport !== 'electron' || typeof context.senderId !== 'number') return null
      const target = headlessExportTargets.get(context.senderId) ?? null
      headlessExportTargets.delete(context.senderId)
      return target
    },
    headless: isHeadlessMode,
    labels: () => ({
      saveTitle: tm('dlgSaveTitle'), fileFilter: tm('filterMarkdown'),
      untitledFile: tm('untitledFile'), pickImage: tm('dlgPickImage'),
      imageFilter: tm('filterImages'), saveImage: tm('dlgSaveImage'),
    }),
    onSaved: (context, path, previousPath) => {
      const id = context.senderId
      if (context.transport !== 'electron' || typeof id !== 'number') return
      savePathByWc.set(id, path)
      openPathByWc.set(id, path)
      const allowed = allowedByWc.get(id) ?? new Set<string>()
      allowed.add(path)
      allowedByWc.set(id, allowed)
      dirtyByWc.delete(id)
      const contents = webContentsForMarkdown(id)
      if (contents && previousPath !== path) fileSavedHook?.(contents, path)
    },
    onSaveResult: (context, result) => {
      if (context.transport !== 'electron' || typeof context.senderId !== 'number') return
      const waiter = saveWaiters.get(context.senderId)
      saveWaiters.delete(context.senderId)
      waiter?.(result.ok && !('canceled' in result))
    },
    onExported: (_context, path, kind) => {
      if (kind === 'docs') docxExportedHook?.(path)
      else if (kind === 'pdf') openExportedPdf(path)
      else shell.showItemInFolder(join(path, 'page-01.png'))
    },
    printHtmlPdf: printMarkdownPdf,
  })
}

const markdownContents = new Map<number, WebContents>()
function webContentsForMarkdown(id: number): WebContents | undefined {
  const contents = markdownContents.get(id)
  return contents && !contents.isDestroyed() ? contents : undefined
}

function ensureMarkdownBackend(): void {
  if (markdownBackend) return
  const userData = app.getPath('userData')
  const core = new BackendCore()
  configureMarkdownBackend(core, createLibraryStore({
    recentPath: join(userData, 'recent.json'),
    starredPath: join(userData, 'starred.json'),
    settingsPath: join(userData, 'app-settings.json'),
  }))
  core.register('app:get-language', () => getUiLang())
  attachElectronBackend({
    core, ipcMain,
    contextForEvent: (event) => {
      const parent = event.sender?.id ? webContentsForMarkdown(event.sender.id) : undefined
      const win = parent ? BrowserWindow.fromWebContents(parent) ?? undefined : undefined
      return {
        dialog: {
          showOpenDialog: (options) => showOpenDialogWithMemory(dialog, win, options as Electron.OpenDialogOptions),
          showSaveDialog: (options) => showSaveDialogWithMemory(dialog, win, options as Electron.SaveDialogOptions),
          showMessageBox: async (options) => {
            const result = win
              ? await dialog.showMessageBox(win, options as Electron.MessageBoxOptions)
              : await dialog.showMessageBox(options as Electron.MessageBoxOptions)
            return { response: result.response }
          },
        },
      }
    },
  })
}

let ipcRegistered = false

function registerMarkdownIpc(): void {
  if (ipcRegistered) return
  ipcRegistered = true

  ensureMarkdownBackend()
  registerImageProtocol()

  ipcMain.on(MARKDOWN_CHANNELS.headlessExportDone, (e, result: unknown) => {
    const settle = headlessExportWaiters.get(e.sender.id)
    if (!settle) return
    headlessExportWaiters.delete(e.sender.id)
    const state = result as { ok?: unknown; error?: unknown } | null
    settle({
      ok: state?.ok === true,
      ...(typeof state?.error === 'string' ? { error: state.error } : {}),
    })
  })

  ipcMain.on(MARKDOWN_CHANNELS.dirtyChanged, (e, dirty: unknown) => {
    if (dirty === true) dirtyByWc.add(e.sender.id)
    else dirtyByWc.delete(e.sender.id)
  })

  ipcMain.on(MARKDOWN_CHANNELS.closeSaveResult, (e, ok: unknown) => {
    const waiter = closeSaveWaiters.get(e.sender.id)
    closeSaveWaiters.delete(e.sender.id)
    waiter?.(ok === true)
  })

  ipcMain.on(MARKDOWN_CHANNELS.readTextResult, (e, result: unknown) => {
    const waiter = readTextWaiters.get(e.sender.id)
    readTextWaiters.delete(e.sender.id)
    if (!waiter) return
    if (result && typeof result === 'object' && 'text' in result) {
      waiter({ text: String((result as { text: unknown }).text) })
    } else {
      waiter({ error: 'the document could not be read' })
    }
  })

  // safety net for menu saves the renderer declined without invoking save()
  // (busy / still loading) — the save handler itself resolves the normal path
  ipcMain.on(MARKDOWN_CHANNELS.saveRequestAck, (e, ok: unknown) => {
    const waiter = saveWaiters.get(e.sender.id)
    saveWaiters.delete(e.sender.id)
    waiter?.(ok === true)
  })
}

function grantAndTrack(wc: WebContents, openPath?: string | null): void {
  const wcId = wc.id
  markdownContents.set(wcId, wc)
  const watcher = createDocumentDiskWatcher((path) => {
    if (!wc.isDestroyed()) wc.send(MARKDOWN_CHANNELS.fileChangedOnDisk, path)
  })
  diskWatcherByWc.set(wcId, watcher)
  if (openPath && existsSync(openPath)) {
    openPathByWc.set(wcId, openPath)
    savePathByWc.set(wcId, openPath)
    allowedByWc.set(wcId, new Set([openPath]))
    void watcher.watch(openPath)
  }
  wc.setWindowOpenHandler(({ url }) => {
    const target = safeExternalUrl(url, { allowedProtocols: ['http:', 'https:', 'mailto:'] })
    if (target) void shell.openExternal(target)
    return { action: 'deny' }
  })
  wc.once('destroyed', () => {
    markdownContents.delete(wcId)
    diskWatcherByWc.get(wcId)?.dispose()
    diskWatcherByWc.delete(wcId)
    openPathByWc.delete(wcId)
    allowedByWc.delete(wcId)
    savePathByWc.delete(wcId)
    dirtyByWc.delete(wcId)
    closeSaveWaiters.get(wcId)?.(false)
    closeSaveWaiters.delete(wcId)
    saveWaiters.get(wcId)?.(false)
    saveWaiters.delete(wcId)
  })
}

/** hidden export windows: webContents id -> the PDF path the renderer must write */
const headlessExportTargets = new Map<number, string>()
/** settled by the renderer's headless-export-done message (or by it dying) */
const headlessExportWaiters = new Map<number, (result: HeadlessMarkdownReport) => void>()

interface HeadlessMarkdownReport {
  ok: boolean
  error?: string
}

/**
 * Render `input` to `outPath` with no visible window: a hidden markdown
 * renderer opens the file through the normal pending-open queue and runs the
 * File menu's own PDF export, which already prints in a second hidden window.
 */
export async function exportMarkdownPdfHeadless(
  input: string,
  outPath: string,
  timeoutMs = 180_000,
): Promise<void> {
  registerMarkdownIpc()
  const win = new BrowserWindow({
    show: false,
    width: 1200,
    height: 850,
    webPreferences: {
      preload: runtime.preloadPath,
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
      backgroundThrottling: false,
    },
  })
  const wcId = win.webContents.id
  grantAndTrack(win.webContents, input)
  headlessExportTargets.set(wcId, outPath)
  let timer: ReturnType<typeof setTimeout> | undefined
  try {
    const report = await new Promise<HeadlessMarkdownReport>((resolve) => {
      headlessExportWaiters.set(wcId, resolve)
      win.webContents.on('render-process-gone', (_event, details) =>
        resolve({ ok: false, error: `markdown renderer stopped (${details.reason})` }),
      )
      timer = setTimeout(
        () => resolve({ ok: false, error: `markdown export timed out after ${timeoutMs}ms` }),
        timeoutMs,
      )
      void win.webContents.loadURL(rendererUrl(runtime.rendererUrl, 'markdown'))
    })
    if (!report.ok) throw new Error(report.error ?? 'markdown export failed')
  } finally {
    if (timer) clearTimeout(timer)
    headlessExportWaiters.delete(wcId)
    headlessExportTargets.delete(wcId)
    if (!win.isDestroyed()) win.destroy()
  }
}

export function createMarkdownView(openPath?: string | null): WebContentsView {
  registerMarkdownIpc()
  const view = new WebContentsView({
    webPreferences: {
      preload: runtime.preloadPath,
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
    },
  })
  grantAndTrack(view.webContents, openPath)
  void view.webContents.loadURL(rendererUrl(runtime.rendererUrl, 'markdown'))
  return view
}

/** web-server mode: a browser tab is tracked exactly like a desktop view —
 *  grantAndTrack only touches id/send/isDestroyed/'destroyed'/window-open, all
 *  of which the bridge's tab object provides. The IPC registration the desktop
 *  path does inside createMarkdownView happens here (idempotent). */
export function trackWebTab(webContents: WebContents, openPath?: string | null): void {
  registerMarkdownIpc()
  grantAndTrack(webContents, openPath)
}

/** Standalone window mode: `npm run dev -w @genoffice/markdown`, md path passed via argv */
export function startMarkdownStandalone(): void {
  registerRendererScheme()
  installNavigationGuard(app)
  installContextMenu(app, () => contextMenuLabels(getUiLang()))
  configureMarkdownRuntime({
    preloadPath: join(__dirname, '../preload/index.js'),
    rendererUrl: process.env.ELECTRON_RENDERER_URL,
    rendererFile: join(__dirname, '../renderer/index.html'),
  })
  void app.whenReady().then(() => {
    installRendererProtocol({ markdown: join(__dirname, '../renderer') })
    registerMarkdownIpc()
    const win = new BrowserWindow({
      width: 1200,
      height: 850,
      webPreferences: {
        preload: runtime.preloadPath,
        contextIsolation: true,
        nodeIntegration: false,
        sandbox: true,
      },
    })
    const argPath = process.argv.slice(1).find((a) => /\.(md|markdown)$/i.test(a) && existsSync(a))
    grantAndTrack(win.webContents, argPath)
    void win.loadURL(rendererUrl(runtime.rendererUrl, 'markdown'))
  })
  app.on('window-all-closed', () => app.quit())
}
