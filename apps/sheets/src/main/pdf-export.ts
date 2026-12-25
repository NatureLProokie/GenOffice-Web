/// Print the renderer-laid-out HTML through the native system print dialog.
/// PDF file export is owned by backend-core; this module keeps only the
/// operating-system printer interaction that requires Electron.

import { mkdtemp, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'

import { BrowserWindow } from 'electron'
import { printPdfViaCups, printToPdfOptionsFor } from '@genoffice/electron-utils/print-cups'

import { printOptionsFor } from './print-options'

import type { IpcMainInvokeEvent } from 'electron'
import type { WorkbookExportPdfRequest, WorkbookPrintResult } from '../shared/desktop-api'

/// Print: the same laid-out HTML in a hidden window, handed to the system
/// print dialog with the sheet's page setup preselected. Header / footer
/// templates are a printToPDF feature; the dialog's own header option stands
/// in for them.
export async function printWorkbook(
  event: IpcMainInvokeEvent,
  request: WorkbookExportPdfRequest,
): Promise<WorkbookPrintResult> {
  const owner = BrowserWindow.fromWebContents(event.sender)
  const workDir = await mkdtemp(join(tmpdir(), 'ai-excel-print-'))
  const htmlPath = join(workDir, 'print.html')
  const window = new BrowserWindow({
    show: false,
    ...(owner && !owner.isDestroyed() ? { parent: owner } : {}),
    // Chromium attaches the native Windows print dialog to the printed window;
    // a hidden owner hides the dialog too, so Windows gets a real one
    ...(process.platform === 'win32' && request.deviceName === undefined
      ? { width: 900, height: 700, autoHideMenuBar: true, closable: false, skipTaskbar: true }
      : {}),
    webPreferences: { sandbox: true, javascript: false },
  })
  try {
    await writeFile(htmlPath, request.html, 'utf8')
    await window.loadFile(htmlPath)
    if (process.platform === 'win32' && request.deviceName === undefined) {
      window.show()
      window.focus()
    }
    const printOpts = printOptionsFor(request)
    // A named printer prints silently, and Chromium's silent print on macOS
    // can drop the job outright — no queue entry, no callback error
    // (genoffice#2347). Route through CUPS instead: printToPDF bakes the
    // pages at the request's paper size and margins (print() takes CSS
    // pixels and microns, printToPDF inches), and lp spools a real,
    // diagnosable job.
    if (process.platform === 'darwin' && printOpts.silent) {
      const printed = await window.webContents.printToPDF({
        ...printToPdfOptionsFor({
          marginsIn: request.margins,
          landscape: request.landscape,
          scale: request.scale,
        }),
        // named sizes ('A4') and inch sizes both go through as-is; sheets
        // declare their own @page, so a mixed job keeps each sheet's paper
        pageSize: request.pageSize,
        preferCSSPageSize: true,
      })
      return printPdfViaCups(printed, printOpts)
    }
    const outcome = await new Promise<{ success: boolean; failureReason: string }>((resolve) => {
      window.webContents.print(printOpts, (success, failureReason) =>
        resolve({ success, failureReason }),
      )
    })
    if (outcome.success) return { ok: true }
    return outcome.failureReason === 'Print job canceled'
      ? { ok: false }
      : { ok: false, error: outcome.failureReason }
  } catch (error: unknown) {
    return { ok: false, error: error instanceof Error ? error.message : String(error) }
  } finally {
    window.destroy()
    await rm(workDir, { recursive: true, force: true })
  }
}
