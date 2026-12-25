import { join } from 'node:path'
import type { ApiContext } from '@genoffice/api-contract'
import type { OpenedPptx } from '@genoffice/pptx-engine'
import {
  downloadFontFamily,
  installLocalFontFiles,
  listCatalog,
  normalizeCdnBaseUrl,
  type FontStoreEnv,
} from '@genoffice/electron-utils/font-store'
import { FONT_CATALOG } from '@genoffice/electron-utils/font-catalog'
import {
  familyAvailable,
  fontFileFamilies,
  getPrivateFontData,
  listPrivateFontFaces,
  resetSlidesFontMetrics,
  setUserFontDir,
} from './slides-fonts'
import type { BackendCore } from './core'

export function missingSlidesCatalogFonts(opened: OpenedPptx, env: FontStoreEnv): string[] {
  if (!env.cdnBaseUrl) return []
  const wanted = new Set<string>()
  type TextLike = { paragraphs?: Array<{ runs?: Array<{ fontFamily?: string }> }> }
  const collectText = (text: TextLike | undefined): void => {
    for (const paragraph of text?.paragraphs ?? []) {
      for (const run of paragraph.runs ?? []) if (run.fontFamily) wanted.add(run.fontFamily)
    }
  }
  const walk = (elements: unknown[]): void => {
    for (const element of elements as Array<{
      children?: unknown[]
      text?: TextLike
      rows?: Array<Array<{ text?: TextLike }>>
    }>) {
      if (!element || typeof element !== 'object') continue
      if (element.children) walk(element.children)
      collectText(element.text)
      for (const row of element.rows ?? []) for (const cell of row) collectText(cell.text)
    }
  }
  for (const slide of opened.deck.slides) walk(slide.elements)
  const catalog = new Set(FONT_CATALOG.map((family) => family.family))
  return [...wanted].filter((family) => catalog.has(family) && !env.isFamilyAvailable(family)).sort()
}

export function registerSlidesFontService(core: BackendCore, options: {
  userDataDir: string
  store?: () => FontStoreEnv
  opened(context: ApiContext): OpenedPptx | undefined
  changed(context: ApiContext): void
}): void {
  const dir = join(options.userDataDir, 'fonts')
  setUserFontDir(dir)
  const store = options.store ?? (() => ({
    dir,
    cdnBaseUrl: normalizeCdnBaseUrl(process.env.GENOFFICE_FONT_CDN_URL),
    fetchBytes: async (url: string) => {
      const response = await fetch(url)
      return {
        ok: response.ok,
        status: response.status,
        bytes: response.ok ? new Uint8Array(await response.arrayBuffer()) : new Uint8Array(),
      }
    },
    isFamilyAvailable: familyAvailable,
    fontFileFamilies,
  }))
  const changed = (context: ApiContext): void => {
    resetSlidesFontMetrics()
    options.changed(context)
    context.broadcast?.('slides:fonts-changed', undefined)
  }

  core.register('slides:private-font-faces', () => listPrivateFontFaces())
  core.register('slides:private-font-data', (id) => typeof id === 'string' ? getPrivateFontData(id) : null)
  core.register('slides:font-catalog', () => listCatalog(store()))
  core.register('slides:font-missing', (_params, context) => {
    const opened = options.opened(context)
    return opened ? missingSlidesCatalogFonts(opened, store()) : []
  })
  core.register('slides:font-download', async (family, context) => {
    try {
      await downloadFontFamily(store(), family)
      changed(context)
      return { ok: true }
    } catch (error) {
      return { ok: false, error: error instanceof Error ? error.message : String(error) }
    }
  })
  core.register('slides:font-install-local', async (_params, context) => {
    if (!context.dialog) return { families: [] }
    const result = await context.dialog.showOpenDialog({
      properties: ['openFile', 'multiSelections'],
      filters: [{ name: 'Fonts', extensions: ['ttf', 'otf', 'ttc', 'otc'] }],
    })
    if (result.canceled || context.signal?.aborted) return { families: [] }
    const families = installLocalFontFiles(store(), result.filePaths)
    if (families.length) changed(context)
    return { families }
  })
}
