import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { buildDocx } from '../../docx-engine/tests/helpers/build-docx'
import { BackendCore } from '../src/core'
import { createLibraryStore } from '../src/library'
import { registerEditorRuntimeServices } from '../src/editor-runtime-services'
import { encryptDocx } from '../src/docx-encryption'

let dir: string

beforeEach(() => {
  dir = mkdtempSync(join(tmpdir(), 'docs-file-service-'))
})

afterEach(() => {
  rmSync(dir, { recursive: true, force: true })
})

function createRuntime(dialog: {
  showOpenDialog: (options?: unknown) => Promise<{ canceled: boolean; filePaths: string[] }>
  showSaveDialog: (options?: unknown) => Promise<{ canceled: boolean; filePath?: string }>
  showMessageBox: (options: unknown) => Promise<{ response: number }>
}) {
  const core = new BackendCore()
  const library = createLibraryStore({
    recentPath: join(dir, 'recent.json'),
    starredPath: join(dir, 'starred.json'),
    settingsPath: join(dir, 'settings.json'),
  })
  registerEditorRuntimeServices(core, {
    library,
    userDataDir: dir,
    defaultSaveDir: () => dir,
    authorName: () => 'Test Author',
    uniquePath: (folder, name) => join(folder, name),
    sidecarPath: join(dir, 'sidecar'),
    language: () => 'en',
    slidesImageToPng: async () => null,
  })
  return { core, context: (senderId: number) => ({
    transport: 'web' as const, senderId, meta: { url: '/docs/' }, dialog,
  }) }
}

describe('Docs file operations in backend-core', () => {
  it('saves, opens and decrypts templates without changing the active document session', async () => {
    let selectedPath = join(dir, 'Templates', 'Studio.dotx')
    const dialog = {
      showOpenDialog: async () => ({ canceled: false, filePaths: [selectedPath] }),
      showSaveDialog: async () => ({ canceled: false, filePath: selectedPath }),
      showMessageBox: async () => ({ response: 0 }),
    }
    const { core, context } = createRuntime(dialog)
    const caller = context(11)
    const source = Buffer.from(await buildDocx({ bodyXml: '<w:p><w:r><w:t>Template</w:t></w:r></w:p>' }))
    await expect(core.invoke('docs:save-template', ['Studio.docx', source], caller)).resolves.toMatchObject({
      ok: true, path: selectedPath,
    })
    expect(await core.invoke('docs:list-templates', undefined, caller)).toContainEqual({ name: 'Studio.dotx' })

    selectedPath = join(dir, 'Templates', 'Studio.dotx')
    await expect(core.invoke('docs:open-template', 'Studio.dotx', caller)).resolves.toMatchObject({
      path: '', name: 'Studio.dotx', template: true,
    })

    const protectedPath = join(dir, 'Templates', 'Locked.dotx')
    writeFileSync(protectedPath, await encryptDocx(source, 'template-secret'))
    selectedPath = protectedPath
    await expect(core.invoke('docs:open-template', 'Locked.dotx', caller)).resolves.toMatchObject({
      needsPassword: true, template: true,
    })
    await expect(core.invoke('docs:open-template-decrypt', 'wrong', caller)).resolves.toMatchObject({
      ok: false,
    })
    await expect(core.invoke('docs:open-template-decrypt', 'template-secret', caller)).resolves.toMatchObject({
      ok: true, result: { path: '', template: true },
    })
  })

  it('limits Organizer writes to documents opened by the same renderer', async () => {
    const sourcePath = join(dir, 'Styles.docx')
    writeFileSync(sourcePath, await buildDocx({ bodyXml: '<w:p/>' }))
    const dialog = {
      showOpenDialog: async () => ({ canceled: false, filePaths: [sourcePath] }),
      showSaveDialog: async () => ({ canceled: true }),
      showMessageBox: async () => ({ response: 0 }),
    }
    const { core, context } = createRuntime(dialog)
    await expect(core.invoke('docs:organizer-open', undefined, context(12))).resolves.toMatchObject({ path: sourcePath })
    const updated = Buffer.from(await buildDocx({ bodyXml: '<w:p><w:r><w:t>Updated</w:t></w:r></w:p>' }))
    await expect(core.invoke('docs:organizer-save', [sourcePath, updated], context(13))).resolves.toMatchObject({
      ok: false, error: 'the file was not opened in the Organizer',
    })
    await expect(core.invoke('docs:organizer-save', [sourcePath, updated], context(12))).resolves.toEqual({ ok: true })
    expect(readFileSync(sourcePath)).toEqual(updated)
  })

  it('exports Markdown media to the chosen folder and rejects ungranted paths', async () => {
    const outputPath = join(dir, 'Report.md')
    const media = Buffer.from('markdown image bytes')
    const dialog = {
      showOpenDialog: async () => ({ canceled: true, filePaths: [] }),
      showSaveDialog: async () => ({ canceled: false, filePath: outputPath }),
      showMessageBox: async () => ({ response: 0 }),
    }
    const { core, context } = createRuntime(dialog)
    const caller = context(14)
    const markdown = '![image](__genoffice_media__/image1.png)'
    await expect(core.invoke('docs:export-markdown', [
      'Report.docx', markdown, [{ name: 'image1.png', src: 'data:image/png;base64,' + media.toString('base64') }],
    ], caller)).resolves.toMatchObject({ ok: true, path: outputPath, imagesDropped: 0 })
    expect(readFileSync(outputPath, 'utf8')).toBe('![image](Report_files/image1.png)')
    expect(readFileSync(join(dir, 'Report_files', 'image1.png'))).toEqual(media)

    const ungranted = join(dir, 'private.md')
    await expect(core.invoke('docs:export-html', ['Report.docx', '<p>secret</p>', ungranted], caller)).resolves.toMatchObject({
      ok: false, error: 'export target is not an authorized path',
    })
    expect(existsSync(ungranted)).toBe(false)
  })
})
