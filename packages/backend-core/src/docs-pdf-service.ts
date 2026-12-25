import { randomUUID } from 'node:crypto'
import { readFile, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { basename, join } from 'node:path'
import { PDFDocument } from 'pdf-lib'
import type { ApiContext } from '@genoffice/api-contract'
import { atomicWriteFile } from './atomic-write'
import type { BackendCore } from './core'
import { addPdfInternalLinks, sanitizePdfLinks } from './docx-pdf-links'
import { validPrintGeometry } from './docx-print-args'
import { rendererStateKey } from './renderer-state-key'

export interface DocsPdfRenderRequest {
  widthTwips: number
  heightTwips: number
  scale?: number
  html?: string
}

export interface DocsPdfHostOptions {
  render?: (context: ApiContext, request: DocsPdfRenderRequest) => Promise<Uint8Array>
  canExportPath?: (context: ApiContext, path: string) => boolean
  onExported?: (context: ApiContext, path: string) => void
  imageDirectory?: (context: ApiContext) => string | undefined
  labels?: () => { exportPdf?: string; chooseExportFolder?: string }
}

interface ExportSession {
  paths: Set<string>
  images: Set<string>
  temps: Set<string>
}

/** PDF assembly, output grants and image-export files belong to the calling editor. */
export function registerDocsPdfService(core: BackendCore, options: DocsPdfHostOptions = {}) {
  const sessions = new Map<string, ExportSession>()
  const cleanup = async (state: ExportSession) => {
    await Promise.all([...state.temps].map((path) => rm(path, { force: true }).catch(() => {})))
  }
  const session = (context: ApiContext): ExportSession | null => {
    const key = rendererStateKey(context)
    if (!key || context.signal?.aborted) return null
    let state = sessions.get(key)
    if (!state) {
      state = { paths: new Set(), images: new Set(), temps: new Set() }
      sessions.set(key, state)
      const created = state
      context.signal?.addEventListener('abort', () => {
        sessions.delete(key)
        void cleanup(created)
      }, { once: true })
    }
    return state
  }
  const outputPath = async (context: ApiContext, name: unknown, requested: unknown) => {
    const state = session(context)
    if (!state) return { error: 'renderer identity is unavailable' }
    if (requested !== undefined && requested !== null && requested !== '') {
      const job = context.headlessExport
      const jobPath = job?.editor === 'docs' && job.format === 'pdf' && job.outputPath
      if (typeof requested !== 'string' || (jobPath
        ? requested !== jobPath
        : !state.paths.has(requested) && !options.canExportPath?.(context, requested))) {
        return { error: 'export target is not an authorized path' }
      }
      return { path: requested, state }
    }
    const selection = await context.dialog?.showSaveDialog({
      title: options.labels?.().exportPdf ?? 'Export PDF',
      defaultPath: String(name || 'Document').replace(/\.docx$/i, '') + '.pdf',
      filters: [{ name: 'PDF', extensions: ['pdf'] }],
    })
    if (!selection?.filePath || selection.canceled || context.signal?.aborted) return {}
    state.paths.add(selection.filePath)
    return { path: selection.filePath, state }
  }
  const savePdf = async (context: ApiContext, state: ExportSession, path: string, bytes: Uint8Array) => {
    const temporary = state.temps.has(path)
    if (context.signal?.aborted) return { ok: false }
    await atomicWriteFile(path, bytes)
    if (context.signal?.aborted && temporary) {
      await rm(path, { force: true })
      return { ok: false }
    }
    if (!temporary && !context.headlessExport && !context.signal?.aborted) options.onExported?.(context, path)
    return { ok: true, path }
  }
  const withLinks = async (bytes: Uint8Array, links: unknown) => {
    if (!Array.isArray(links) || links.length === 0) return bytes
    const pdf = await PDFDocument.load(bytes)
    if (addPdfInternalLinks(pdf, sanitizePdfLinks(links, pdf.getPageCount())) === 0) return bytes
    return pdf.save()
  }
  const render = async (context: ApiContext, width: number, height: number, scale?: number, html?: string) => {
    if (context.transport === 'electron' && context.printPdf) {
      return context.printPdf({ widthTwips: width, heightTwips: height, scale })
    }
    if (!options.render) throw new Error('PDF rendering is unavailable in this host.')
    if (typeof html !== 'string' || !html.trim() || html.length > 32 * 1024 * 1024) {
      throw new Error('The editor did not provide a printable document snapshot.')
    }
    return options.render(context, { widthTwips: width, heightTwips: height, scale, html })
  }

  core.register('docs:print-pdf-buffer', async (params, context) => {
    const [width, height, scale, html] = Array.isArray(params) ? params : []
    if (!validPrintGeometry(width, height, scale)) return { ok: false, error: 'invalid page size or scale' }
    if (context.signal?.aborted) return { ok: false }
    try {
      const bytes = await render(context, width as number, height as number, scale as number | undefined, html as string | undefined)
      return { ok: true, base64: Buffer.from(bytes).toString('base64') }
    } catch (error) {
      return { ok: false, error: String(error) }
    }
  })
  core.register('docs:export-pdf', async (params, context) => {
    const [name, width, height, requested, scale, links, html] = Array.isArray(params) ? params : []
    if (!validPrintGeometry(width, height, scale)) return { ok: false, error: 'invalid page size or scale' }
    const target = await outputPath(context, name, requested)
    if (!target.path || !target.state) return { ok: false, ...(target.error ? { error: target.error } : {}) }
    try {
      const bytes = await withLinks(
        await render(context, width as number, height as number, scale as number | undefined, html as string | undefined),
        links,
      )
      return await savePdf(context, target.state, target.path, bytes)
    } catch (error) {
      return { ok: false, error: String(error), path: target.path }
    }
  })
  core.register('docs:save-merged-pdf', async (params, context) => {
    const [name, parts, requested, links] = Array.isArray(params) ? params : []
    if (!Array.isArray(parts) || !parts.every((part) => typeof part === 'string')) {
      return { ok: false, error: 'invalid PDF parts' }
    }
    const target = await outputPath(context, name, requested)
    if (!target.path || !target.state) return { ok: false, ...(target.error ? { error: target.error } : {}) }
    try {
      const merged = await PDFDocument.create()
      for (const base64 of parts) {
        if (context.signal?.aborted) return { ok: false }
        const part = await PDFDocument.load(Buffer.from(base64, 'base64'))
        for (const page of await merged.copyPages(part, part.getPageIndices())) merged.addPage(page)
      }
      addPdfInternalLinks(merged, sanitizePdfLinks(links, merged.getPageCount()))
      return await savePdf(context, target.state, target.path, await merged.save())
    } catch (error) {
      return { ok: false, error: String(error), path: target.path }
    }
  })
  core.register('docs:pick-export-images-target', async (_params, context) => {
    const state = session(context)
    if (!state) return null
    const preset = options.imageDirectory?.(context)
    const result = preset ? {canceled:false,filePaths:[preset]} : await context.dialog?.showOpenDialog({
      title: options.labels?.().chooseExportFolder ?? 'Export images',
      properties: ['openDirectory', 'createDirectory'],
    })
    const dir = result?.filePaths[0]
    if (!dir || result?.canceled || context.signal?.aborted) return null
    const pdfPath = join(tmpdir(), 'genoffice-docs-images-' + randomUUID() + '.pdf')
    state.images.add(dir)
    state.paths.add(pdfPath)
    state.temps.add(pdfPath)
    return { dir, pdfPath }
  })
  core.register('docs:take-export-pdf', async (params, context) => {
    const state = session(context)
    if (typeof params !== 'string' || !state?.temps.has(params)) {
      return { ok: false, error: 'not an image-export temp file' }
    }
    state.temps.delete(params)
    state.paths.delete(params)
    try {
      return { ok: true, base64: (await readFile(params)).toString('base64') }
    } catch (error) {
      return { ok: false, error: String(error) }
    } finally {
      await rm(params, { force: true }).catch(() => {})
    }
  })
  core.register('docs:write-export-image', async (params, context) => {
    const [dir, name, base64] = Array.isArray(params) ? params : []
    if (typeof dir !== 'string' || !session(context)?.images.has(dir)) {
      return { ok: false, error: 'export target is not an authorized folder' }
    }
    if (typeof name !== 'string' || name !== basename(name) || !/^[^/\\]+\.png$/i.test(name)) {
      return { ok: false, error: 'invalid image file name' }
    }
    if (typeof base64 !== 'string') return { ok: false, error: 'invalid image data' }
    try {
      const path = join(dir, name)
      await atomicWriteFile(path, Buffer.from(base64, 'base64'))
      return { ok: true, path }
    } catch (error) {
      return { ok: false, error: String(error) }
    }
  })

  return { close: () => Promise.all([...sessions.values()].map(cleanup)).then(() => sessions.clear()) }
}
