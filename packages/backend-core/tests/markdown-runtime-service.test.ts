import { existsSync } from 'node:fs'
import { mkdir, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import type { ApiContext } from '@genoffice/api-contract'
import type { SaveMarkdownResult } from '@genoffice/api-contract/markdown'
import { createBackendCore, createLibraryStore, registerMarkdownRuntimeService } from '../src'

let dir: string
let runtime: ReturnType<typeof registerMarkdownRuntimeService>
let core: ReturnType<typeof createBackendCore>

beforeEach(async () => {
  dir = await mkdtemp(join(tmpdir(), 'markdown-runtime-'))
  core = createBackendCore()
  runtime = registerMarkdownRuntimeService(core, {
    userDataDir: dir,
    defaultSaveDir: () => dir,
    library: createLibraryStore({
      recentPath: join(dir, 'recent.json'),
      starredPath: join(dir, 'starred.json'),
      settingsPath: join(dir, 'app-settings.json'),
    }),
    printHtmlPdf: async () => Buffer.from('%PDF-1.7\n'),
  })
})

afterEach(async () => {
  await runtime.close()
  await rm(dir, { recursive: true, force: true })
})

function context(path?: string, extra: Partial<ApiContext> = {}): ApiContext {
  return {
    transport: 'web', senderId: 1,
    meta: { url: 'http://localhost/markdown/?' + new URLSearchParams(path ? { path } : {}) },
    ...extra,
  }
}

describe('Markdown shared runtime', () => {
  it('keeps adapter sessions independent and rejects external edits until acknowledged', async () => {
    const path = join(dir, 'note.md')
    const otherPath = join(dir, 'desktop.md')
    await writeFile(path, '# Note')
    await writeFile(otherPath, '# Desktop')
    const web = context(path)
    const desktop = context(undefined, { transport: 'electron' })
    expect(await core.invoke('markdown:consume-pending', undefined, web)).toBe(path)
    await core.invoke('markdown:save', { text: '# Desktop', mode: 'save' }, {
      ...desktop,
      dialog: { showSaveDialog: async () => ({ canceled: false, filePath: otherPath }) } as ApiContext['dialog'],
    })
    expect(await core.invoke('markdown:consume-pending', undefined, desktop)).toBe(otherPath)
    expect(await core.invoke('markdown:read-file', path, web)).toBe('# Note')
    await writeFile(path, '# A longer external edit')
    expect(await core.invoke('markdown:save', { text: '# Local', mode: 'save' }, web))
      .toMatchObject({ ok: false, conflict: true })
    expect(await readFile(path, 'utf8')).toBe('# A longer external edit')
    await core.invoke('markdown:ack-file-changed-on-disk', undefined, web)
    expect(await core.invoke('markdown:save', { text: '# Local', mode: 'save' }, web))
      .toEqual({ ok: true, path })
    await expect(core.invoke('markdown:read-file', otherPath, web)).rejects.toMatchObject({ code: 'permission-denied' })
  })

  it('moves owned image references on Save As and uses the new path for subsequent saves', async () => {
    const source = join(dir, 'source', 'note.md')
    const target = join(dir, 'target', 'copy.md')
    await mkdir(join(dir, 'source'))
    await mkdir(join(dir, 'target'))
    await writeFile(source, '# Note')
    const ctx = context(source, {
      dialog: { showSaveDialog: async () => ({ canceled: false, filePath: target }) } as ApiContext['dialog'],
    })
    const relativeImage = await core.invoke('markdown:save-image', { base64: 'iVBORw0KGgo=', ext: 'png' }, ctx) as string
    expect(relativeImage).toMatch(/^assets\//)
    const text = '# Note\n![image](' + relativeImage + ')'
    const saved = await core.invoke('markdown:save', { text, mode: 'saveAs', imageSources: [relativeImage] }, ctx) as SaveMarkdownResult
    expect(saved).toMatchObject({ ok: true, path: target })
    const targetText = await readFile(target, 'utf8')
    const imageSource = /!\[image\]\(([^)]+)\)/.exec(targetText)![1]
    expect(await readFile(join(dir, 'target', imageSource))).toEqual(Buffer.from('iVBORw0KGgo=', 'base64'))
    expect(await core.invoke('markdown:consume-pending', undefined, ctx)).toBe(target)
    await core.invoke('markdown:save', { text: targetText + '\nSaved again', mode: 'save' }, ctx)
    expect(await readFile(target, 'utf8')).toContain('Saved again')
    expect(await readFile(source, 'utf8')).toBe('# Note')
  })

  it('saves displayed data and local images through the adapter dialog', async () => {
    const path = join(dir, 'note.md')
    const target = join(dir, 'download.png')
    await writeFile(path, '# Image')
    const showSaveDialog = vi.fn(async () => ({ canceled: false, filePath: target }))
    const ctx = context(path, { dialog: { showSaveDialog } as unknown as ApiContext['dialog'] })
    const base64 = 'iVBORw0KGgo='
    expect(await core.invoke('markdown:save-image-as', 'data:image/png;base64,' + base64, ctx))
      .toEqual({ ok: true, path: target })
    expect(await readFile(target)).toEqual(Buffer.from(base64, 'base64'))
    const relativeImage = await core.invoke('markdown:save-image', { base64, ext: 'png' }, ctx) as string
    const assetUrl = 'md-asset:///' + join(dir, relativeImage).replace(/\\/g, '/')
    expect(await core.invoke('markdown:save-image-as', assetUrl, ctx)).toEqual({ ok: true, path: target })
    expect(await core.invoke('markdown:save-image-as', 'file:///etc/passwd', ctx)).toEqual({ ok: false })
    expect(showSaveDialog).toHaveBeenCalledTimes(2)
  })

  it('cleans image-export sessions and isolates them between browser tabs', async () => {
    const exportsDir = join(dir, 'images')
    await mkdir(exportsDir)
    const ctx = context(undefined, {
      dialog: { showOpenDialog: async () => ({ canceled: false, filePaths: [exportsDir] }) } as ApiContext['dialog'],
    })
    const prepared = await core.invoke('markdown:prepare-image-export', { html: '<p>hello</p>', suggestedName: 'pages' }, ctx) as { ok: true; id: string }
    expect(prepared.ok).toBe(true)
    expect(await core.invoke('markdown:write-export-image', [prepared.id, 1, 'iVBORw0KGgo='], context(undefined, { senderId: 2 })))
      .toMatchObject({ ok: false })
    expect(await core.invoke('markdown:write-export-image', [prepared.id, 1, 'iVBORw0KGgo='], ctx))
      .toMatchObject({ ok: true })
    const finished = await core.invoke('markdown:finish-image-export', [prepared.id, true], ctx) as { path: string }
    expect(existsSync(join(finished.path, 'page-01.png'))).toBe(true)
  })
})
