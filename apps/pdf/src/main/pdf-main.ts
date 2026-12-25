import {existsSync} from 'node:fs'
import {join} from 'node:path'
import { BrowserWindow, WebContentsView, app, dialog, ipcMain, shell } from 'electron'
import type { WebContents } from 'electron'
import type { ApiContext } from '@genoffice/api-contract'
import {BackendCore} from '@genoffice/backend-core/core'
import {registerPdfRuntimeService,type PdfRuntimeService,type PdfRuntimeOptions} from '@genoffice/backend-core/pdf/runtime-service'
import {attachElectronBackend} from '@genoffice/backend-adapter-electron'
import {createGeneratedDocument} from '@genoffice/backend-core/document-creation'
import {uniquePathIn} from '@genoffice/backend-core/file-name'
import {carriesOldVersions} from '@genoffice/backend-core/pdf/save-pdf'
import {listSystemCertificates,openSystemSigner} from './system-certificates'
import type {CreateDocumentRequest,CreateDocumentResult} from '../shared/ipc'
import {
  configuredAuthorName,
  readPdfDefaultZoom,
  configuredDefaultSaveDir,
  contextMenuLabels,
  installContextMenu,
  installNavigationGuard,
  printHtmlToPdf,
  safeExternalUrl,
  showOpenDialogWithMemory,
  installRendererProtocol,
  registerRendererScheme,
  rendererUrl,
} from '@genoffice/electron-utils'
import { createI18n, getUiLang } from '@genoffice/i18n'
import { PDF_CHANNELS } from '../shared/ipc'
import { printJobOptions, printOutcome } from '@genoffice/electron-utils/print-job'
import {
  printFileViaCups,
  printPdfViaCups,
  printToPdfOptionsFor,
} from '@genoffice/electron-utils/print-cups'
import {
  DRIVER_OPTION_NAMES,
  queryPrinterOptions,
  queueHasDuplex,
} from '@genoffice/electron-utils/printer-options'
export { movePdfFileNoClobber } from '@genoffice/backend-core/pdf/auto-rename'
export type { NoClobberFileOps, NoClobberMoveResult } from '@genoffice/backend-core/pdf/auto-rename'

/** 1-based page positions for the system print page-list. */
function validPrintPages(pages: unknown): number[] | undefined {
  if (pages === undefined) return undefined
  if (!Array.isArray(pages) || pages.length === 0 || pages.length > 100_000) return undefined
  const clean = pages.filter((n) => typeof n === 'number' && Number.isInteger(n) && n >= 1)
  return clean.length === pages.length ? clean : undefined
}

import {defaultPrinterName,queryPaperSizes} from '@genoffice/electron-utils/paper-sizes'
const tDlg = createI18n({
  zh: {
    dlgExportImages: '导出图片到文件夹',
    dlgExtract: '抽取页面为 PDF',
    dlgInsert: '选择要导入的 PDF',
    dlgSplit: '拆分 PDF 到文件夹',
    dlgMerge: '选择要合并的 PDF',
    dlgMergeSave: '合并 PDF 保存为',
    dlgMergePages: '合并页面保存为',
    dlgReplace: '选择用于替换的 PDF',
    dlgSplitPages: '拆分页面保存为',
    dlgRedactCopy: '保存涂黑副本为',
    dlgPickCertificate: '选择证书文件',
    dlgSignedCopy: '保存已签名副本为',
    filterCertificate: '证书文件 (.p12, .pfx)',
    filterPdf: 'PDF 文档',
    closeUnsavedMsg: '此 PDF 有未保存的更改。',
    closeUnsavedDetail: '关闭前是否保存？',
    btnSave: '保存',
    btnDontSave: '不保存',
    btnCancel: '取消',
  },
  en: {
    dlgExportImages: 'Export Images to Folder',
    dlgExtract: 'Extract Pages as PDF',
    dlgInsert: 'Choose a PDF to Import',
    dlgSplit: 'Split PDF into Folder',
    dlgMerge: 'Choose PDFs to Merge',
    dlgMergeSave: 'Save Merged PDF As',
    dlgMergePages: 'Save Merged Pages As',
    dlgReplace: 'Choose a Replacement PDF',
    dlgSplitPages: 'Save Split Pages As',
    dlgRedactCopy: 'Save Redacted Copy As',
    dlgPickCertificate: 'Choose a Certificate File',
    dlgSignedCopy: 'Save Signed Copy As',
    filterCertificate: 'Certificate Files (.p12, .pfx)',
    filterPdf: 'PDF Documents',
    closeUnsavedMsg: 'This PDF has unsaved changes.',
    closeUnsavedDetail: 'Do you want to save them before closing?',
    btnSave: 'Save',
    btnDontSave: "Don't Save",
    btnCancel: 'Cancel',
  },
  vi: {
    dlgExportImages: 'Xuất hình ảnh vào thư mục',
    dlgExtract: 'Trích xuất các trang dưới dạng PDF',
    dlgInsert: 'Chọn một tệp PDF để nhập',
    dlgSplit: 'Tách PDF vào thư mục',
    dlgMerge: 'Chọn các tệp PDF để ghép',
    dlgMergeSave: 'Lưu tệp PDF đã ghép dưới dạng',
    dlgMergePages: 'Lưu các trang đã ghép dưới dạng',
    dlgReplace: 'Chọn một tệp PDF thay thế',
    dlgSplitPages: 'Lưu các trang đã tách dưới dạng',
    dlgRedactCopy: 'Lưu bản sao đã che thông tin dưới dạng',
    dlgPickCertificate: 'Chọn tệp chứng chỉ',
    dlgSignedCopy: 'Lưu bản sao đã ký dưới dạng',
    filterCertificate: 'Tệp chứng chỉ (.p12, .pfx)',
    filterPdf: 'Tài liệu PDF',
    closeUnsavedMsg: 'Tệp PDF này có những thay đổi chưa được lưu.',
    closeUnsavedDetail: 'Bạn có muốn lưu các thay đổi trước khi đóng không?',
    btnSave: 'Lưu',
    btnDontSave: 'Không lưu',
    btnCancel: 'Hủy',
  },
  tr: {
    dlgExportImages: 'Görselleri klasöre aktar',
    dlgExtract: 'Sayfaları PDF olarak ayıkla',
    dlgInsert: 'İçe aktarılacak bir PDF seçin',
    dlgSplit: "PDF'yi klasöre böl",
    dlgMerge: 'Birleştirilecek PDF dosyalarını seçin',
    dlgMergeSave: "Birleştirilmiş PDF'yi farklı kaydet",
    dlgMergePages: 'Birleştirilmiş sayfaları farklı kaydet',
    dlgReplace: 'Yerine konacak bir PDF seçin',
    dlgSplitPages: 'Bölünmüş sayfaları farklı kaydet',
    dlgRedactCopy: 'Karartılmış kopyayı farklı kaydet',
    dlgPickCertificate: 'Sertifika dosyası seçin',
    dlgSignedCopy: 'İmzalı kopyayı farklı kaydet',
    filterCertificate: 'Sertifika dosyaları (.p12, .pfx)',
    filterPdf: 'PDF belgeleri',
    closeUnsavedMsg: 'Bu PDF kaydedilmemiş değişiklikler içeriyor.',
    closeUnsavedDetail: 'Kapatmadan önce değişiklikleri kaydetmek istiyor musunuz?',
    btnSave: 'Kaydet',
    btnDontSave: 'Kaydetme',
    btnCancel: 'İptal',
  },
  hu: {
    dlgExportImages: 'Képek exportálása mappába',
    dlgExtract: 'Oldalak kinyerése PDF-ként',
    dlgInsert: 'Importálandó PDF kiválasztása',
    dlgSplit: 'PDF felosztása mappába',
    dlgMerge: 'Egyesítendő PDF-fájlok kiválasztása',
    dlgMergeSave: 'Egyesített PDF mentése másként',
    dlgMergePages: 'Egyesített oldalak mentése másként',
    dlgReplace: 'Helyettesítő PDF kiválasztása',
    dlgSplitPages: 'Felosztott oldalak mentése másként',
    dlgRedactCopy: 'Kitakart másolat mentése másként',
    dlgPickCertificate: 'Tanúsítványfájl kiválasztása',
    dlgSignedCopy: 'Aláírt másolat mentése másként',
    filterCertificate: 'Tanúsítványfájlok (.p12, .pfx)',
    filterPdf: 'PDF-dokumentumok',
    closeUnsavedMsg: 'A PDF-ben mentetlen módosítások vannak.',
    closeUnsavedDetail: 'Mented a módosításokat a bezárás előtt?',
    btnSave: 'Mentés',
    btnDontSave: 'Ne mentsd',
    btnCancel: 'Mégse',
  },
  ja: {
    dlgExportImages: '画像をフォルダに書き出す',
    dlgExtract: 'ページを PDF として抽出',
    dlgInsert: 'インポートする PDF を選択',
    dlgSplit: 'PDF をフォルダに分割',
    dlgMerge: '結合する PDF を選択',
    dlgMergeSave: '結合した PDF の保存先',
    dlgMergePages: '結合したページの保存先',
    dlgReplace: '差し替え用の PDF を選択',
    dlgSplitPages: '分割したページの保存先',
    dlgRedactCopy: '墨消し済みコピーの保存先',
    dlgPickCertificate: '証明書ファイルを選択',
    dlgSignedCopy: '署名済みコピーの保存先',
    filterCertificate: '証明書ファイル (.p12, .pfx)',
    filterPdf: 'PDF ドキュメント',
    closeUnsavedMsg: 'この PDF に未保存の変更があります。',
    closeUnsavedDetail: '閉じる前に保存しますか？',
    btnSave: '保存',
    btnDontSave: '保存しない',
    btnCancel: 'キャンセル',
  },
  ko: {
    dlgExportImages: '이미지를 폴더로 내보내기',
    dlgExtract: '페이지를 PDF로 추출',
    dlgInsert: '가져올 PDF 선택',
    dlgSplit: 'PDF를 폴더로 분할',
    dlgMerge: '병합할 PDF 선택',
    dlgMergeSave: '병합된 PDF 저장',
    dlgMergePages: '합쳐진 페이지 저장',
    dlgReplace: '교체할 PDF 선택',
    dlgSplitPages: '분할된 페이지 저장',
    dlgRedactCopy: '마스킹된 복사본 저장',
    dlgPickCertificate: '인증서 파일 선택',
    dlgSignedCopy: '서명된 사본 저장',
    filterCertificate: '인증서 파일 (.p12, .pfx)',
    filterPdf: 'PDF 문서',
    closeUnsavedMsg: '이 PDF에 저장하지 않은 변경 사항이 있습니다.',
    closeUnsavedDetail: '닫기 전에 저장하시겠습니까?',
    btnSave: '저장',
    btnDontSave: '저장 안 함',
    btnCancel: '취소',
  },
  fr: {
    dlgExportImages: 'Exporter les images vers un dossier',
    dlgExtract: 'Extraire les pages en PDF',
    dlgInsert: 'Choisir un PDF à importer',
    dlgSplit: 'Diviser le PDF dans un dossier',
    dlgMerge: 'Choisir les PDF à fusionner',
    dlgMergeSave: 'Enregistrer le PDF fusionné sous',
    dlgMergePages: 'Enregistrer les pages fusionnées sous',
    dlgReplace: 'Choisir un PDF de remplacement',
    dlgSplitPages: 'Enregistrer les pages divisées sous',
    dlgRedactCopy: 'Enregistrer la copie caviardée sous',
    dlgPickCertificate: 'Choisir un fichier de certificat',
    dlgSignedCopy: 'Enregistrer la copie signée sous',
    filterCertificate: 'Fichiers de certificat (.p12, .pfx)',
    filterPdf: 'Documents PDF',
    closeUnsavedMsg: 'Ce PDF contient des modifications non enregistrées.',
    closeUnsavedDetail: 'Voulez-vous les enregistrer avant de fermer ?',
    btnSave: 'Enregistrer',
    btnDontSave: 'Ne pas enregistrer',
    btnCancel: 'Annuler',
  },
  de: {
    dlgExportImages: 'Bilder in Ordner exportieren',
    dlgExtract: 'Seiten als PDF extrahieren',
    dlgInsert: 'Zu importierendes PDF wählen',
    dlgSplit: 'PDF in Ordner aufteilen',
    dlgMerge: 'Zu vereinende PDFs wählen',
    dlgMergeSave: 'Zusammengeführtes PDF speichern unter',
    dlgMergePages: 'Zusammengefasste Seiten speichern unter',
    dlgReplace: 'Ersatz-PDF wählen',
    dlgSplitPages: 'Geteilte Seiten speichern unter',
    dlgRedactCopy: 'Geschwärzte Kopie speichern unter',
    dlgPickCertificate: 'Zertifikatdatei wählen',
    dlgSignedCopy: 'Signierte Kopie speichern unter',
    filterCertificate: 'Zertifikatdateien (.p12, .pfx)',
    filterPdf: 'PDF-Dokumente',
    closeUnsavedMsg: 'Dieses PDF enthält ungespeicherte Änderungen.',
    closeUnsavedDetail: 'Vor dem Schließen speichern?',
    btnSave: 'Speichern',
    btnDontSave: 'Nicht speichern',
    btnCancel: 'Abbrechen',
  },
  es: {
    dlgExportImages: 'Exportar imágenes a una carpeta',
    dlgExtract: 'Extraer páginas como PDF',
    dlgInsert: 'Elegir un PDF para importar',
    dlgSplit: 'Dividir PDF en una carpeta',
    dlgMerge: 'Elegir PDF para combinar',
    dlgMergeSave: 'Guardar PDF combinado como',
    dlgMergePages: 'Guardar páginas combinadas como',
    dlgReplace: 'Elegir un PDF de reemplazo',
    dlgSplitPages: 'Guardar páginas divididas como',
    dlgRedactCopy: 'Guardar copia censurada como',
    dlgPickCertificate: 'Elegir un archivo de certificado',
    dlgSignedCopy: 'Guardar copia firmada como',
    filterCertificate: 'Archivos de certificado (.p12, .pfx)',
    filterPdf: 'Documentos PDF',
    closeUnsavedMsg: 'Este PDF tiene cambios sin guardar.',
    closeUnsavedDetail: '¿Quieres guardarlos antes de cerrar?',
    btnSave: 'Guardar',
    btnDontSave: 'No guardar',
    btnCancel: 'Cancelar',
  },
  th: {
    dlgExportImages: 'ส่งออกรูปภาพไปยังโฟลเดอร์',
    dlgExtract: 'แยกหน้าเป็น PDF',
    dlgInsert: 'เลือก PDF ที่จะนำเข้า',
    dlgSplit: 'แยก PDF ไปยังโฟลเดอร์',
    dlgMerge: 'เลือก PDF ที่จะรวม',
    dlgMergeSave: 'บันทึก PDF ที่รวมแล้วเป็น',
    dlgMergePages: 'บันทึกหน้าที่รวมแล้วเป็น',
    dlgReplace: 'เลือก PDF สำหรับแทนที่',
    dlgSplitPages: 'บันทึกหน้าที่แยกแล้วเป็น',
    dlgRedactCopy: 'บันทึกสำเนาที่ปิดทับเป็น',
    dlgPickCertificate: 'เลือกไฟล์ใบรับรอง',
    dlgSignedCopy: 'บันทึกสำเนาที่ลงนามแล้วเป็น',
    filterCertificate: 'ไฟล์ใบรับรอง (.p12, .pfx)',
    filterPdf: 'เอกสาร PDF',
    closeUnsavedMsg: 'PDF นี้มีการเปลี่ยนแปลงที่ยังไม่ได้บันทึก',
    closeUnsavedDetail: 'ต้องการบันทึกก่อนปิดหรือไม่?',
    btnSave: 'บันทึก',
    btnDontSave: 'ไม่บันทึก',
    btnCancel: 'ยกเลิก',
  },
  id: {
    dlgExportImages: 'Ekspor gambar ke folder',
    dlgExtract: 'Ekstrak halaman sebagai PDF',
    dlgInsert: 'Pilih PDF untuk diimpor',
    dlgSplit: 'Pisahkan PDF ke folder',
    dlgMerge: 'Pilih PDF untuk digabung',
    dlgMergeSave: 'Simpan PDF gabungan sebagai',
    dlgMergePages: 'Simpan halaman gabungan sebagai',
    dlgReplace: 'Pilih PDF pengganti',
    dlgSplitPages: 'Simpan halaman terpisah sebagai',
    dlgRedactCopy: 'Simpan Salinan Teredaksi Sebagai',
    dlgPickCertificate: 'Pilih Berkas Sertifikat',
    dlgSignedCopy: 'Simpan Salinan Bertanda Tangan Sebagai',
    filterCertificate: 'Berkas Sertifikat (.p12, .pfx)',
    filterPdf: 'Dokumen PDF',
    closeUnsavedMsg: 'PDF ini memiliki perubahan yang belum disimpan.',
    closeUnsavedDetail: 'Simpan sebelum menutup?',
    btnSave: 'Simpan',
    btnDontSave: 'Jangan Simpan',
    btnCancel: 'Batal',
  },
  ru: {
    dlgExportImages: 'Экспорт изображений в папку',
    dlgExtract: 'Извлечь страницы в PDF',
    dlgInsert: 'Выберите PDF для импорта',
    dlgSplit: 'Разделить PDF в папку',
    dlgMerge: 'Выберите PDF для объединения',
    dlgMergeSave: 'Сохранить объединённый PDF как',
    dlgMergePages: 'Сохранить объединённые страницы как',
    dlgReplace: 'Выберите PDF для замены',
    dlgSplitPages: 'Сохранить разделённые страницы как',
    dlgRedactCopy: 'Сохранить затемнённую копию как',
    dlgPickCertificate: 'Выберите файл сертификата',
    dlgSignedCopy: 'Сохранить подписанную копию как',
    filterCertificate: 'Файлы сертификатов (.p12, .pfx)',
    filterPdf: 'Документы PDF',
    closeUnsavedMsg: 'В этом PDF есть несохранённые изменения.',
    closeUnsavedDetail: 'Сохранить их перед закрытием?',
    btnSave: 'Сохранить',
    btnDontSave: 'Не сохранять',
    btnCancel: 'Отмена',
  },
  ar: {
    dlgExportImages: 'تصدير الصور إلى مجلد',
    dlgExtract: 'استخراج الصفحات كملف PDF',
    dlgInsert: 'اختر PDF للاستيراد',
    dlgSplit: 'تقسيم PDF إلى مجلد',
    dlgMerge: 'اختر ملفات PDF للدمج',
    dlgMergeSave: 'حفظ PDF المدمج باسم',
    dlgMergePages: 'حفظ الصفحات المدمجة باسم',
    dlgReplace: 'اختر PDF بديلاً',
    dlgSplitPages: 'حفظ الصفحات المقسّمة باسم',
    dlgRedactCopy: 'حفظ النسخة المنقّحة باسم',
    dlgPickCertificate: 'اختيار ملف شهادة',
    dlgSignedCopy: 'حفظ النسخة الموقّعة باسم',
    filterCertificate: 'ملفات الشهادات (.p12, .pfx)',
    filterPdf: 'مستندات PDF',
    closeUnsavedMsg: 'يحتوي هذا الـ PDF على تغييرات غير محفوظة.',
    closeUnsavedDetail: 'هل تريد حفظها قبل الإغلاق؟',
    btnSave: 'حفظ',
    btnDontSave: 'عدم الحفظ',
    btnCancel: 'إلغاء',
  },
  pt: {
    dlgExportImages: 'Exportar imagens para pasta',
    dlgExtract: 'Extrair páginas como PDF',
    dlgInsert: 'Escolher um PDF para importar',
    dlgSplit: 'Dividir PDF em uma pasta',
    dlgMerge: 'Escolher PDFs para mesclar',
    dlgMergeSave: 'Salvar PDF mesclado como',
    dlgMergePages: 'Salvar páginas combinadas como',
    dlgReplace: 'Escolher um PDF de substituição',
    dlgSplitPages: 'Salvar páginas divididas como',
    dlgRedactCopy: 'Salvar cópia censurada como',
    dlgPickCertificate: 'Escolher um arquivo de certificado',
    dlgSignedCopy: 'Salvar cópia assinada como',
    filterCertificate: 'Arquivos de certificado (.p12, .pfx)',
    filterPdf: 'Documentos PDF',
    closeUnsavedMsg: 'Este PDF tem alterações não salvas.',
    closeUnsavedDetail: 'Deseja salvá-las antes de fechar?',
    btnSave: 'Salvar',
    btnDontSave: 'Não Salvar',
    btnCancel: 'Cancelar',
  },
  it: {
    dlgExportImages: 'Esporta immagini in una cartella',
    dlgExtract: 'Estrai pagine come PDF',
    dlgInsert: 'Scegli un PDF da importare',
    dlgSplit: 'Dividi il PDF in una cartella',
    dlgMerge: 'Scegli i PDF da unire',
    dlgMergeSave: 'Salva il PDF unito come',
    dlgMergePages: 'Salva le pagine combinate come',
    dlgReplace: 'Scegli un PDF sostitutivo',
    dlgSplitPages: 'Salva le pagine divise come',
    dlgRedactCopy: 'Salva copia oscurata con nome',
    dlgPickCertificate: 'Scegli un file di certificato',
    dlgSignedCopy: 'Salva copia firmata con nome',
    filterCertificate: 'File di certificato (.p12, .pfx)',
    filterPdf: 'Documenti PDF',
    closeUnsavedMsg: 'Questo PDF contiene modifiche non salvate.',
    closeUnsavedDetail: 'Vuoi salvarle prima di chiudere?',
    btnSave: 'Salva',
    btnDontSave: 'Non salvare',
    btnCancel: 'Annulla',
  },
  pl: {
    dlgExportImages: 'Eksportuj obrazy do folderu',
    dlgExtract: 'Wyodrębnij strony jako PDF',
    dlgInsert: 'Wybierz PDF do zaimportowania',
    dlgSplit: 'Podziel PDF do folderu',
    dlgMerge: 'Wybierz pliki PDF do scalenia',
    dlgMergeSave: 'Zapisz scalony PDF jako',
    dlgMergePages: 'Zapisz scalone strony jako',
    dlgReplace: 'Wybierz PDF zastępczy',
    dlgSplitPages: 'Zapisz podzielone strony jako',
    dlgRedactCopy: 'Zapisz zaczernioną kopię jako',
    dlgPickCertificate: 'Wybierz plik certyfikatu',
    dlgSignedCopy: 'Zapisz podpisaną kopię jako',
    filterCertificate: 'Pliki certyfikatów (.p12, .pfx)',
    filterPdf: 'Dokumenty PDF',
    closeUnsavedMsg: 'Ten PDF ma niezapisane zmiany.',
    closeUnsavedDetail: 'Czy zapisać je przed zamknięciem?',
    btnSave: 'Zapisz',
    btnDontSave: 'Nie zapisuj',
    btnCancel: 'Anuluj',
  },
  cs: {
    dlgExportImages: 'Exportovat obrázky do složky',
    dlgExtract: 'Extrahovat stránky jako PDF',
    dlgInsert: 'Vyberte PDF k importu',
    dlgSplit: 'Rozdělit PDF do složky',
    dlgMerge: 'Vyberte soubory PDF ke sloučení',
    dlgMergeSave: 'Uložit sloučený PDF jako',
    dlgMergePages: 'Uložit sloučené stránky jako',
    dlgReplace: 'Vyberte náhradní PDF',
    dlgSplitPages: 'Uložit rozdělené stránky jako',
    dlgRedactCopy: 'Uložit začerněnou kopii jako',
    dlgPickCertificate: 'Vyberte soubor certifikátu',
    dlgSignedCopy: 'Uložit podepsanou kopii jako',
    filterCertificate: 'Soubory certifikátů (.p12, .pfx)',
    filterPdf: 'Dokumenty PDF',
    closeUnsavedMsg: 'Tento PDF obsahuje neuložené změny.',
    closeUnsavedDetail: 'Chcete je před zavřením uložit?',
    btnSave: 'Uložit',
    btnDontSave: 'Neukládat',
    btnCancel: 'Zrušit',
  },
  nl: {
    dlgExportImages: 'Afbeeldingen naar map exporteren',
    dlgExtract: "Pagina's extraheren als PDF",
    dlgInsert: 'Kies een PDF om te importeren',
    dlgSplit: 'PDF splitsen naar map',
    dlgMerge: "Kies PDF's om samen te voegen",
    dlgMergeSave: 'Samengevoegde PDF opslaan als',
    dlgMergePages: "Gecombineerde pagina's opslaan als",
    dlgReplace: 'Kies een vervangende PDF',
    dlgSplitPages: "Gesplitste pagina's opslaan als",
    dlgRedactCopy: 'Zwartgemaakte kopie opslaan als',
    dlgPickCertificate: 'Certificaatbestand kiezen',
    dlgSignedCopy: 'Ondertekende kopie opslaan als',
    filterCertificate: 'Certificaatbestanden (.p12, .pfx)',
    filterPdf: 'PDF-documenten',
    closeUnsavedMsg: 'Deze PDF bevat niet-opgeslagen wijzigingen.',
    closeUnsavedDetail: 'Wilt u ze opslaan voordat u sluit?',
    btnSave: 'Opslaan',
    btnDontSave: 'Niet opslaan',
    btnCancel: 'Annuleren',
  },
  ms: {
    dlgExportImages: 'Eksport imej ke folder',
    dlgExtract: 'Ekstrak halaman sebagai PDF',
    dlgInsert: 'Pilih PDF untuk diimport',
    dlgSplit: 'Pisahkan PDF ke folder',
    dlgMerge: 'Pilih PDF untuk digabungkan',
    dlgMergeSave: 'Simpan PDF gabungan sebagai',
    dlgMergePages: 'Simpan halaman gabungan sebagai',
    dlgReplace: 'Pilih PDF pengganti',
    dlgSplitPages: 'Simpan halaman dipisah sebagai',
    dlgRedactCopy: 'Simpan Salinan Teredaksi Sebagai',
    dlgPickCertificate: 'Pilih Fail Sijil',
    dlgSignedCopy: 'Simpan Salinan Bertandatangan Sebagai',
    filterCertificate: 'Fail Sijil (.p12, .pfx)',
    filterPdf: 'Dokumen PDF',
    closeUnsavedMsg: 'PDF ini mempunyai perubahan yang belum disimpan.',
    closeUnsavedDetail: 'Simpan sebelum menutup?',
    btnSave: 'Simpan',
    btnDontSave: 'Jangan Simpan',
    btnCancel: 'Batal',
  },
  he: {
    dlgExportImages: 'ייצוא תמונות לתיקייה',
    dlgExtract: 'חילוץ עמודים כ-PDF',
    dlgInsert: 'בחרו PDF לייבוא',
    dlgSplit: 'פיצול PDF לתיקייה',
    dlgMerge: 'בחרו קובצי PDF למיזוג',
    dlgMergeSave: 'שמירת ה-PDF הממוזג בשם',
    dlgMergePages: 'שמירת העמודים המאוחדים בשם',
    dlgReplace: 'בחרו PDF חלופי',
    dlgSplitPages: 'שמירת העמודים המפוצלים בשם',
    dlgRedactCopy: 'שמירת עותק מושחר בשם',
    dlgPickCertificate: 'בחירת קובץ אישור',
    dlgSignedCopy: 'שמירת עותק חתום בשם',
    filterCertificate: 'קובצי אישורים (.p12, .pfx)',
    filterPdf: 'מסמכי PDF',
    closeUnsavedMsg: 'ב-PDF הזה יש שינויים שלא נשמרו.',
    closeUnsavedDetail: 'האם לשמור אותם לפני הסגירה?',
    btnSave: 'שמירה',
    btnDontSave: 'אל תשמור',
    btnCancel: 'ביטול',
  },
  hi: {
    dlgExportImages: 'चित्र फ़ोल्डर में निर्यात करें',
    dlgExtract: 'पृष्ठों को PDF के रूप में निकालें',
    dlgInsert: 'आयात करने के लिए PDF चुनें',
    dlgSplit: 'PDF को फ़ोल्डर में विभाजित करें',
    dlgMerge: 'मर्ज करने के लिए PDF चुनें',
    dlgMergeSave: 'मर्ज किया गया PDF इस रूप में सहेजें',
    dlgMergePages: 'संयोजित पृष्ठ इस रूप में सहेजें',
    dlgReplace: 'प्रतिस्थापन के लिए PDF चुनें',
    dlgSplitPages: 'विभाजित पृष्ठ इस रूप में सहेजें',
    dlgRedactCopy: 'काला किया गया प्रति इस रूप में सहेजें',
    dlgPickCertificate: 'प्रमाणपत्र फ़ाइल चुनें',
    dlgSignedCopy: 'हस्ताक्षरित प्रति इस रूप में सहेजें',
    filterCertificate: 'प्रमाणपत्र फ़ाइलें (.p12, .pfx)',
    filterPdf: 'PDF दस्तावेज़',
    closeUnsavedMsg: 'इस PDF में सहेजे नहीं गए परिवर्तन हैं।',
    closeUnsavedDetail: 'क्या बंद करने से पहले उन्हें सहेजना चाहते हैं?',
    btnSave: 'सहेजें',
    btnDontSave: 'न सहेजें',
    btnCancel: 'रद्द करें',
  },
  'zh-TW': {
    dlgExportImages: '匯出圖片到資料夾',
    dlgExtract: '擷取頁面為 PDF',
    dlgInsert: '選擇要匯入的 PDF',
    dlgSplit: '拆分 PDF 到資料夾',
    dlgMerge: '選擇要合併的 PDF',
    dlgMergeSave: '合併 PDF 儲存為',
    dlgMergePages: '合併頁面儲存為',
    dlgReplace: '選擇用於取代的 PDF',
    dlgSplitPages: '拆分頁面儲存為',
    dlgRedactCopy: '儲存塗黑副本為',
    dlgPickCertificate: '選擇憑證檔案',
    dlgSignedCopy: '儲存已簽署副本為',
    filterCertificate: '憑證檔案 (.p12, .pfx)',
    filterPdf: 'PDF 文件',
    closeUnsavedMsg: '此 PDF 有未儲存的變更。',
    closeUnsavedDetail: '關閉前是否儲存？',
    btnSave: '儲存',
    btnDontSave: '不儲存',
    btnCancel: '取消',
  },
})
type DlgKey =
  | 'dlgExportImages'
  | 'dlgExtract'
  | 'dlgInsert'
  | 'dlgSplit'
  | 'dlgMerge'
  | 'dlgMergeSave'
  | 'dlgMergePages'
  | 'dlgReplace'
  | 'dlgSplitPages'
  | 'dlgRedactCopy'
  | 'dlgPickCertificate'
  | 'dlgSignedCopy'
  | 'filterCertificate'
  | 'filterPdf'
  | 'closeUnsavedMsg'
  | 'closeUnsavedDetail'
  | 'btnSave'
  | 'btnDontSave'
  | 'btnCancel'
const tm = (key: DlgKey) => tDlg(getUiLang(), key)
export const pdfMergeDialogLabels = () => ({ title: tm('dlgMerge'), filter: tm('filterPdf') })

interface RuntimePaths {
  preloadPath: string
  rendererUrl?: string
  rendererFile?: string
  /** Shell router used to open generated PDFs in a new GenOffice tab. */
  openGeneratedPath?: (path: string) => boolean
  /** Host-owned cross-app document creator (the shell routes DOCX into Docs). */
  createDocument?: (request: CreateDocumentRequest) => Promise<CreateDocumentResult>
}

let runtime: RuntimePaths = { preloadPath: '' }

export function configurePdfRuntime(paths: RuntimePaths): void {
  runtime = paths
}


export const pdfHostCapabilities:Pick<PdfRuntimeOptions,'label'|'certificateStore'|'revealFile'>={
 label:tm,certificateStore:{listSystemCertificates,openSystemSigner},revealFile:(_context,path)=>shell.showItemInFolder(path),
}
function createStandaloneDocument(request:CreateDocumentRequest):Promise<CreateDocumentResult>{
 return createGeneratedDocument(request,{
   defaultDirectory:()=>configuredDefaultSaveDir(app),
   uniquePath:uniquePathIn,
   renderPdf:(_title,html)=>printHtmlToPdf(html,()=>new BrowserWindow({show:false,webPreferences:{sandbox:true,javascript:false}})),
   openCreated:path=>{if(path.toLowerCase().endsWith('.pdf'))openGeneratedPdf(path);else shell.showItemInFolder(path)},
 })
}
function openGeneratedPdf(path: string): void {
  try {
    if (runtime.openGeneratedPath?.(path)) return
  } catch (err) {
    // The file is already safely persisted; a tab-opening failure must not
    // report the merge itself as failed.
    console.warn('[pdf] Failed to open generated PDF:', err)
  }
  // Standalone PDF mode has no shell tab router. If routing is unavailable or
  // rejects the path, reveal the persisted output so success is never silent.
  shell.showItemInFolder(path)
}
const closeSaveWaiters = new Map<number, (ok: boolean) => void>()
let pdfRedactionSavedHook: ((wc: WebContents, path: string) => void) | null = null

export function setPdfRedactionSavedHook(hook: (wc: WebContents, path: string) => void): void {
  pdfRedactionSavedHook = hook
}


const pdfTrackedContents=new Map<number,WebContents>()
let pdfBackendRuntime:{service:PdfRuntimeService;context(contents:WebContents):ApiContext}|undefined
let ipcRegistered=false
export function setPdfBackendRuntime(service:PdfRuntimeService,context:(contents:WebContents)=>ApiContext):void{
  pdfBackendRuntime={service,context}
}
function backend(){
 if(!pdfBackendRuntime)throw new Error('PDF backend has not been initialized.')
 return pdfBackendRuntime
}
function mountPdfBackend(){
 const core=new BackendCore()
 const userDataDir=app.getPath?.('userData')??process.cwd()
 const service=registerPdfRuntimeService(core,{
   ...pdfHostCapabilities,userDataDir,
   defaultSaveDir:()=>configuredDefaultSaveDir(app),authorName:()=>configuredAuthorName(app),
   defaultZoom:()=>readPdfDefaultZoom(join(userDataDir,'app-settings.json')),
   locale:()=>app.getLocale(),platform:process.platform,defaultPrinterName,queryPaperSizes,
   ocrPage:async png=>(await import('@genoffice/backend-core/pdf/ocr')).ocrPagePng(png),
   createDocument:request=>(runtime.createDocument??createStandaloneDocument)(request as CreateDocumentRequest),
   onGeneratedPdf:(_context,path)=>{openGeneratedPdf(path);return true},
   mergeDialogLabels:pdfMergeDialogLabels,
   onAutoRenamed:(context,oldPath,newPath)=>{const wc=pdfTrackedContents.get(context.senderId as number);if(wc)notifyPdfBackendAutoRenamed(wc,oldPath,newPath)},
   onDocumentReplaced:(context,path)=>{const wc=pdfTrackedContents.get(context.senderId as number);if(wc)notifyPdfBackendDocumentReplaced(wc,path)},
 })
 setPdfBackendRuntime(service,contents=>({transport:'electron',senderId:contents.id,emit:(channel,payload)=>{if(!contents.isDestroyed())contents.send(channel,payload)}}))
 core.register('app:get-language',()=>getUiLang())
 attachElectronBackend({core,ipcMain,contextForEvent:event=>{
   const parent=()=>BrowserWindow.fromWebContents(event.sender as WebContents)
   return {dialog:{
     showOpenDialog:options=>showOpenDialogWithMemory(dialog,parent()??undefined,options as Electron.OpenDialogOptions),
     showSaveDialog:options=>{const owner=parent();return owner?dialog.showSaveDialog(owner,options as Electron.SaveDialogOptions):dialog.showSaveDialog(options as Electron.SaveDialogOptions)},
     showMessageBox:options=>dialog.showMessageBox(options as Electron.MessageBoxOptions),
   }}
 }})
}
export function notifyPdfBackendDocumentReplaced(contents:WebContents,path:string):void{
 pdfRedactionSavedHook?.(contents,path)
}
export function notifyPdfBackendAutoRenamed(contents:WebContents,oldPath:string,newPath:string):void{
 pdfRenamedHook?.(contents,oldPath,newPath)
}
/** Whether a Save As of this file is written out whole even with nothing pending */
export function pdfCarriesOldVersions(path: string): boolean {
  return carriesOldVersions(path)
}

export function pdfIsDirty(webContentsId: number): boolean {
  const contents=pdfTrackedContents.get(webContentsId)
 return !!contents&&backend().service.isDirty(backend().context(contents))
}

/** Drop the dirty flag (webContents.reload does not destroy the view). */
export function clearPdfDirty(webContentsId: number): void {
  const contents = pdfTrackedContents.get(webContentsId)
  if (contents && pdfBackendRuntime)
    void pdfBackendRuntime.service
      .setDirty(pdfBackendRuntime.context(contents), false)
      .catch(console.error)
}

// ── Content-derived auto-naming (pdf's analog of sheets' autoRenameWorkbook) ──

/** Paths of shell-created blank PDFs still carrying their untitled name; only these may auto-rename */
const untitledPdfPaths = new Set<string>()
/** Shell hook fired after an auto-rename so the tab title / recents / project mapping follow the file */
let pdfRenamedHook: ((wc: WebContents, oldPath: string, newPath: string) => void) | null = null

/** Called by the shell right after "New PDF" writes the blank file to disk */
export function markPdfUntitledPath(path: string): void {
  untitledPdfPaths.add(path)
}

/**
 * The shell renamed or moved the file this view shows (home Folders / Files
 * pane): re-key every per-view record and tell the renderer, so the next save
 * writes to the new location instead of recreating the old one.
 */
export function pdfFileRenamed(contents: WebContents, oldPath: string, newPath: string): void {
  pdfBackendRuntime?.service.fileRenamed(pdfBackendRuntime.context(contents), oldPath, newPath)
  if (!contents.isDestroyed()) contents.send(PDF_CHANNELS.fileRenamed, newPath)
}

export function setPdfRenamedHook(
  hook: (wc: WebContents, oldPath: string, newPath: string) => void,
): void {
  pdfRenamedHook = hook
}

/**
 * Close guard for the pdf renderer: true means proceed with closing.
 * Clean → true; dirty → Save / Don't Save / Cancel. On Save, ask the renderer to
 * write to disk and await the result; on failure or timeout stay open (renderer
 * has already shown the error).
 */
export async function requestPdfClose(
  contents: WebContents,
  parent?: BrowserWindow | null,
): Promise<boolean> {
  if (!pdfIsDirty(contents.id) || contents.isDestroyed()) return true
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
  if (response === 1) return true
  return await requestRendererSave(contents, true)
}

function requestRendererSave(contents: WebContents, flushAll: boolean): Promise<boolean> {
  return new Promise<boolean>((resolve) => {
    const timer = setTimeout(() => {
      closeSaveWaiters.delete(contents.id)
      resolve(false)
    }, 600_000)
    closeSaveWaiters.set(contents.id, (ok) => {
      clearTimeout(timer)
      resolve(ok)
    })
    contents.send(PDF_CHANNELS.closeSaveRequest, { flushAll })
  })
}

/** Ask the renderer to write pending edits to disk; clean views resolve true immediately.
 *  flushAll (export flows): the file must then hold everything on screen, so the form field
 *  whose card is open is written too; menu Save leaves it to Done */
export function flushPdfSave(contents: WebContents, flushAll = false): Promise<boolean> {
  if (contents.isDestroyed() || !pdfIsDirty(contents.id)) return Promise.resolve(true)
  return requestRendererSave(contents, flushAll)
}

/** Menu Print: ask the renderer to run its print flow (save, rasterize, system dialog) */
export function sendPdfPrintRequest(contents: WebContents): void {
  if (!contents.isDestroyed()) contents.send(PDF_CHANNELS.printRequest)
}

/**
 * Marks the whole Save As flow (dialog included) for the renderer, which pauses
 * autosave meanwhile: opening the save dialog blurs the window, and a
 * blur-triggered autosave would write the pending edits into the original file.
 */
export function setPdfSaveAsInFlight(contents: WebContents, inFlight: boolean): void {
  if (!contents.isDestroyed()) contents.send(PDF_CHANNELS.saveAsFlow, inFlight)
}

/**
 * Menu Save As: grant targetPath to the view, then ask the renderer to apply its
 * pending edits onto the source bytes and write the result to targetPath only.
 * The original file is never written (non-destructive Save As).
 */
export function requestPdfSaveAs(contents: WebContents, targetPath: string): Promise<boolean> {
  if (contents.isDestroyed()) return Promise.resolve(false)
  if (pdfBackendRuntime)
    return pdfBackendRuntime.service.requestSaveAs(pdfBackendRuntime.context(contents), targetPath)
  return Promise.resolve(false)
}
function canRead(contents: WebContents, path: string): boolean {
  return backend().service.canRead(backend().context(contents), path)
}

function registerPdfIpc():void{
 if(ipcRegistered)return
 if(!pdfBackendRuntime)mountPdfBackend()
 ipcRegistered=true
  ipcMain.handle(PDF_CHANNELS.printers, async (e) => {
    const printers = await e.sender.getPrintersAsync()
    return printers.map((p) => ({ name: p.name, displayName: p.displayName || p.name }))
  })

  ipcMain.handle(PDF_CHANNELS.print, async (e, job: unknown) => {
    const opts = printJobOptions(job)
    // the renderer's print stylesheet already lays one rasterized page per sheet
    if (process.platform === 'darwin' && opts.silent) {
      // Chromium's silent print on macOS can drop the job outright — no queue
      // entry, no callback error (genoffice#2347). Route through CUPS:
      // printToPDF bakes the sheets at the document's own paper size (the
      // renderer measured it), and lp spools a real, diagnosable job.
      const printed = await e.sender.printToPDF(
        printToPdfOptionsFor({
          marginsIn: { top: 0, bottom: 0, left: 0, right: 0 },
          ...(opts.pageSizeIn
            ? { widthIn: opts.pageSizeIn.width, heightIn: opts.pageSizeIn.height }
            : {}),
        }),
      )
      return printPdfViaCups(printed, opts)
    }
    return new Promise<{ ok: boolean; error?: string }>((resolve) => {
      e.sender.print({ margins: { marginType: 'none' }, ...opts }, (success, failureReason) => {
        resolve(printOutcome(success, failureReason, opts.silent))
      })
    })
  })

  ipcMain.handle(PDF_CHANNELS.printFile, async (e, request: unknown) => {
    if (typeof request !== 'object' || request === null) {
      throw new Error('pdf: malformed print-file request')
    }
    const req = request as Record<string, unknown>
    if (typeof req.path !== 'string' || !canRead(e.sender, req.path)) {
      throw new Error('pdf: path not granted to this view')
    }
    const opts = printJobOptions(req)
    const pages = validPrintPages(req.pages)
    return printFileViaCups(req.path, opts, pages)
  })

  ipcMain.handle(PDF_CHANNELS.printerDuplex, async (_e, queue: unknown) => {
    if (process.platform !== 'darwin' || typeof queue !== 'string') return null
    const name = queue || (await defaultPrinterName())
    return name ? ((await queueHasDuplex(name)) ?? null) : null
  })

  ipcMain.handle(PDF_CHANNELS.printImposed, async (e, request: unknown) => {
    try {
      const { service, context } = backend()
      const bytes = await service.imposePrintBytes(context(e.sender), request)
      return await printPdfViaCups(bytes, printJobOptions(request))
    } catch (err) {
      return { ok: false, error: err instanceof Error ? err.message : String(err) }
    }
  })
  ipcMain.handle(PDF_CHANNELS.printerOptions, async (_e, queue: unknown) => {
    if (typeof queue !== 'string' || !/^[A-Za-z0-9_.+-]{1,128}$/.test(queue)) return []
    const groups = await queryPrinterOptions(queue)
    return groups.filter((g) => DRIVER_OPTION_NAMES.includes(g.name))
  })
  ipcMain.on(PDF_CHANNELS.closeSaveResult, (e, ok: unknown) => {
    const waiter = closeSaveWaiters.get(e.sender.id)
    closeSaveWaiters.delete(e.sender.id)
    waiter?.(ok === true)
  })
}
function grantAndTrack(wc:WebContents,openPath?:string|null):void{
 const wcId=wc.id
 pdfTrackedContents.set(wcId,wc)
 const path=openPath&&existsSync(openPath)?openPath:null
 const context=backend().context(wc)
 backend().service.track(context,path,path?untitledPdfPaths.delete(path):false)
  // External links inside the PDF (Link annots with target=_blank) go to the system browser
  wc.setWindowOpenHandler(({ url }) => {
    const target = safeExternalUrl(url, { allowedProtocols: ['http:', 'https:', 'mailto:'] })
    if (target) void shell.openExternal(target)
    return { action: 'deny' }
  })
  wc.once('destroyed', () => {
    pdfTrackedContents.delete(wcId)
    backend().service.forget(context)
    closeSaveWaiters.get(wcId)?.(false)
    closeSaveWaiters.delete(wcId)
  })
  // reload() remounts the renderer without destroying webContents, so the
  // destroyed handler never runs. A remount discards in-memory edits; the
  // close guard must not still think the tab is dirty.
  wc.on('did-start-loading', () => {
    clearPdfDirty(wcId)
  })
}

export function createPdfView(openPath?: string | null): WebContentsView {
  registerPdfIpc()
  const view = new WebContentsView({
    webPreferences: {
      preload: runtime.preloadPath,
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
    },
  })
  grantAndTrack(view.webContents, openPath)
  void view.webContents.loadURL(rendererUrl(runtime.rendererUrl, 'pdf'))
  return view
}

/** web-server mode: a browser tab is tracked exactly like a desktop view (see
 *  grantAndTrack — id/send/isDestroyed/'destroyed'/window-open only); the IPC
 *  registration the desktop path does inside createPdfView happens here */
export function trackWebTab(webContents: WebContents, openPath?: string | null): void {
  registerPdfIpc()
  grantAndTrack(webContents, openPath)
}

/** Standalone window mode: `npm run dev -w @genoffice/pdf`, pdf path passed via argv */
export function startPdfStandalone(): void {
  registerRendererScheme()
  installNavigationGuard(app)
  installContextMenu(app, () => contextMenuLabels(getUiLang()))
  configurePdfRuntime({
    preloadPath: join(__dirname, '../preload/index.js'),
    rendererUrl: process.env.ELECTRON_RENDERER_URL,
    rendererFile: join(__dirname, '../renderer/index.html'),
    createDocument: createStandaloneDocument,
  })
  void app.whenReady().then(() => {
    installRendererProtocol({ pdf: join(__dirname, '../renderer') })
    registerPdfIpc()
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
    const argPath = process.argv.slice(1).find((a) => /\.pdf$/i.test(a) && existsSync(a))
    grantAndTrack(win.webContents, argPath)
    void win.loadURL(rendererUrl(runtime.rendererUrl, 'pdf'))
  })
  app.on('window-all-closed', () => app.quit())
}
