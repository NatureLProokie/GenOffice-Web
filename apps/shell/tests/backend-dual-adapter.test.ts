import { createHash } from 'node:crypto'
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { API_METHODS } from '@genoffice/api-contract'
import {
  createBackendCore,
  createLibraryStore,
  registerEditorRuntimeServices,
} from '@genoffice/backend-core'
import { attachElectronBackend } from '@genoffice/backend-adapter-electron'
import { createWebBackend } from '@genoffice/backend-adapter-web'

/** Both adapters dispatch the same backend-core instance and see the same state. */
describe('desktop + web adapters share one backend-core', () => {
  let dir: string
  let note: string

  beforeEach(() => {
    dir = mkdtempSync(join(tmpdir(), 'dual-adapter-'))
    note = join(dir, 'note.txt')
    writeFileSync(note, 'hello')
  })
  afterEach(() => {
    rmSync(dir, { recursive: true, force: true })
  })

  it('exposes identical settings and knowledge-base results through ipcMain and the web adapter', async () => {
    const core = createBackendCore({
      settingsPath: join(dir, 'app-settings.json'),
      knowledgeBase: {
        starredPaths: () => [note],
        search: () => [{ path: note, name: 'note.txt', ext: 'txt', snippetText: 'hello' }],
      },
    })

    const handlers = new Map<string, (event: unknown, ...args: unknown[]) => unknown>()
    attachElectronBackend({
      core,
      ipcMain: {
        handle(channel, listener) {
          handlers.set(channel, listener as (event: unknown, ...args: unknown[]) => unknown)
        },
      },
    })
    const web = createWebBackend(core)

    const writeDesktop = handlers.get(API_METHODS.settingsWrite)!
    await writeDesktop({ sender: { id: 1 } }, { theme: 'dark' })
    expect(await web.invoke(API_METHODS.settingsRead)).toEqual({ theme: 'dark' })

    const listDesktop = handlers.get(API_METHODS.kbList)!
    const desktopFiles = await listDesktop({ sender: { id: 1 } })
    const webFiles = await web.invoke(API_METHODS.kbList)
    expect(webFiles).toEqual(desktopFiles)

    const hits = await web.invoke(API_METHODS.kbSearch, { q: 'hello' })
    expect(hits).toEqual([
      {
        path: note,
        name: 'note.txt',
        ext: 'txt',
        folder: dir.split(/[\\/]/).pop(),
        snippet: 'hello',
      },
    ])
  })

  it('routes an adopted Docs session through Electron core saves and renderer teardown', async () => {
    const core = createBackendCore()
    const library = createLibraryStore({
      recentPath: join(dir, 'recent.json'),
      starredPath: join(dir, 'starred.json'),
      settingsPath: join(dir, 'app-settings.json'),
    })
    const filePath = join(dir, 'adopted.docx')
    const initialBytes = Buffer.from('opened document')
    const savedBytes = Buffer.from('saved by the shared service')
    writeFileSync(filePath, initialBytes)
    const grantedPaths = new Set([filePath])
    const runtime = registerEditorRuntimeServices(core, {
      library,
      userDataDir: dir,
      defaultSaveDir: () => dir,
      authorName: () => 'Test Author',
      uniquePath: (folder, name) => join(folder, name),
      sidecarPath: join(dir, 'xlsx-sidecar'),
      language: () => 'en',
      canDocsWritePath: (senderId, path) => senderId === 91 && grantedPaths.has(path),
    })

    let destroyed = false
    let onDestroyed: (() => void) | undefined
    const sender = {
      id: 91,
      getURL: () => 'genoffice-app://docs/index.html',
      isDestroyed: () => destroyed,
      once: (_event: 'destroyed', listener: () => void) => {
        onDestroyed = listener
      },
    }
    const handlers = new Map<string, (event: unknown, ...args: unknown[]) => unknown>()
    attachElectronBackend({
      core,
      ipcMain: {
        handle(channel, listener) {
          handlers.set(channel, listener as (event: unknown, ...args: unknown[]) => unknown)
        },
      },
    })
    const event = { sender }
    const context = {
      transport: 'electron' as const,
      senderId: sender.id,
      meta: { url: sender.getURL() },
    }
    runtime.docs.adoptDocsOpenedDocument(context, {
      path: filePath,
      hash: createHash('sha256').update(initialBytes).digest('hex'),
      encrypted: false,
    })

    await expect(
      handlers.get(API_METHODS.docsSave)!(event, filePath, savedBytes, false),
    ).resolves.toMatchObject({ ok: true })
    expect(readFileSync(filePath)).toEqual(savedBytes)
    await expect(
      handlers.get(API_METHODS.docsWriteRecovery)!(event, filePath, savedBytes),
    ).resolves.toEqual({ ok: true })

    destroyed = true
    onDestroyed?.()
    await expect(
      handlers.get(API_METHODS.docsSave)!(event, filePath, Buffer.from('late write'), false),
    ).resolves.toMatchObject({ ok: false })
    expect(readFileSync(filePath)).toEqual(savedBytes)
    runtime.docs.closeRenderer(context)
    await runtime.close()
  })
})
