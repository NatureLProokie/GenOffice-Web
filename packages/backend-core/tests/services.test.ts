import { mkdtempSync, existsSync, mkdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { API_METHODS, HOME_CHANNELS, type AccountLoginEvent } from '@genoffice/api-contract'
import {
  createBackendCore,
  createGithubStarsService,
  createLibraryStore,
  createPreferencesService,
  registerAccountService,
  registerAiProviderService,
  registerEditorRecentService,
  registerGithubStars,
  registerHomeService,
  registerMcpService,
  registerProjectService,
  registerPreferences,
  type McpRuntime,
} from '../src/index'

let dir: string

beforeEach(() => {
  dir = mkdtempSync(join(tmpdir(), 'backend-services-'))
})
afterEach(() => {
  rmSync(dir, { recursive: true, force: true })
})

describe('preferences service', () => {
  it('persists settings and invokes hooks', async () => {
    const settingsPath = join(dir, 'app-settings.json')
    const seen: string[] = []
    const core = createBackendCore()
    const service = createPreferencesService({
      settingsPath,
      hooks: {
        onThemeChanged: (theme) => seen.push(`theme:${theme}`),
        onLanguageChanged: (lang) => seen.push(`lang:${lang}`),
        getDefaultSaveDir: () => join(dir, 'save'),
      },
    })
    registerPreferences(core, service)

    expect(await core.invoke(HOME_CHANNELS.getTheme)).toBe('system')
    await core.invoke(HOME_CHANNELS.setTheme, 'dark')
    expect(await core.invoke(HOME_CHANNELS.getTheme)).toBe('dark')
    expect(seen).toContain('theme:dark')

    await core.invoke(HOME_CHANNELS.setLanguage, 'ja')
    expect(await core.invoke(HOME_CHANNELS.getLanguage)).toBe('ja')
    expect(seen).toContain('lang:ja')
    expect(JSON.parse(readFileSync(settingsPath, 'utf8'))).toMatchObject({
      theme: 'dark',
      language: 'ja',
    })

    // invalid values are ignored
    await core.invoke(HOME_CHANNELS.setTheme, 'blue')
    expect(await core.invoke(HOME_CHANNELS.getTheme)).toBe('dark')
    expect(await core.invoke(HOME_CHANNELS.getDefaultSaveDir)).toBe(join(dir, 'save'))
  })

  it('normalizes the flattened AI panel preferences', async () => {
    const path = join(dir, 'app-settings.json')
    const service = createPreferencesService({ settingsPath: path })
    const next = service.setAiPanelPrefs({ side: 'left', fontSize: 'large' })
    expect(next.side).toBe('left')
    expect(service.getAiPanelPrefs()).toMatchObject({ side: 'left', fontSize: 'large' })
  })
})

describe('home service', () => {
  it('restores trashed folders after restarting, preserving newer items of the same name', async () => {
    const saveDir = join(dir, 'save')
    const folder = join(saveDir, 'Reports')
    const paths = { userDataDir: dir, settingsPath: join(dir, 'app.json'), defaultSaveDir: () => saveDir }
    const library = createLibraryStore({settingsPath: paths.settingsPath, recentPath: join(dir, 'recent.json'), starredPath: join(dir, 'stars.json')})
    mkdirSync(folder, { recursive: true })
    writeFileSync(join(folder, 'old.md'), 'previous')
    const first = createBackendCore()
    registerHomeService(first, { paths, library })
    await first.invoke(HOME_CHANNELS.deleteFolder, folder)
    expect(existsSync(folder)).toBe(false)
    const second = createBackendCore()
    registerHomeService(second, { paths, library })
    mkdirSync(folder)
    writeFileSync(join(folder, 'new.md'), 'current')
    await second.invoke(HOME_CHANNELS.openTrash, undefined, { transport: 'web', dialog: {
      showOpenDialog: async () => ({canceled: true, filePaths: []}),
      showSaveDialog: async () => ({canceled: true}),
      showMessageBox: async () => ({response: 1}),
    }})
    expect(readFileSync(join(folder, 'new.md'), 'utf8')).toBe('current')
    expect(readFileSync(join(saveDir, 'Reports (2)', 'old.md'), 'utf8')).toBe('previous')
  })

  it('pages recents and handles starred, rename, duplicate and folder operations', async () => {
    const settingsPath = join(dir, 'app-settings.json')
    const saveDir = join(dir, 'save')
    const core = createBackendCore()
    const library = createLibraryStore(
      {
        recentPath: join(dir, 'recent.json'),
        starredPath: join(dir, 'starred.json'),
        settingsPath,
      },
      {},
    )
    const trashed: string[] = []
    const moved: string[] = []
    const home = registerHomeService(core, {
      library,
      paths: { userDataDir: dir, settingsPath, defaultSaveDir: () => saveDir },
      hooks: {
        trashItem: async (p) => {
          if (p.endsWith('locked.docx')) throw new Error('File busy')
          trashed.push(p)
          rmSync(p, { force: true })
        },
        onFileMoved: (from, to) => moved.push(`${from}->${to}`),
      },
    })
    writeFileSync(join(dir, 'placeholder'), '')
    rmSync(join(dir, 'placeholder'))

    // folder roots creates the save dir
    const roots = (await core.invoke(HOME_CHANNELS.folderRoots)) as Array<{ path: string }>
    expect(roots[0].path).toBe(saveDir)

    // create a file, record + star it
    const file = join(saveDir, 'report.docx')
    writeFileSync(file, 'doc')
    library.recordRecentFile(file)
    expect(await core.invoke(HOME_CHANNELS.validateOpenPath, file)).toBe('ok')
    expect(await core.invoke(HOME_CHANNELS.validateOpenPath, join(saveDir, 'missing.docx'))).toBe(
      'missing',
    )
    const outside = join(dir, 'outside.docx')
    writeFileSync(outside, 'outside')
    expect(await core.invoke(HOME_CHANNELS.validateOpenPath, outside)).toBe('refused')
    await core.invoke(HOME_CHANNELS.toggleStar, file)
    expect(await core.invoke(HOME_CHANNELS.starredGroups)).toEqual([])
    expect(library.readStarredFiles()).toEqual([file])
    const page = (await core.invoke(HOME_CHANNELS.recents, { limit: 10 })) as {
      entries: Array<{ path: string }>
    }
    expect(page.entries.map((e) => e.path)).toEqual([file])

    // rename updates recent + notifies the hook
    const renamed = (await core.invoke(HOME_CHANNELS.renameFile, [file, 'renamed.docx'])) as {
      ok: boolean
      path?: string
    }
    expect(renamed.ok).toBe(true)
    expect(library.readRecentFiles()).toEqual([join(saveDir, 'renamed.docx')])
    expect(moved.some((m) => m.includes('renamed.docx'))).toBe(true)

    // duplicate writes a copy and records it
    await core.invoke(HOME_CHANNELS.duplicateFile, join(saveDir, 'renamed.docx'))
    expect(library.readRecentFiles()[0]).toBe(join(saveDir, 'renamed copy.docx'))

    // folder listing sees the files; create/rename/move/delete folders
    const listing = (await core.invoke(HOME_CHANNELS.listFolder, saveDir)) as {
      files: Array<{ name: string }>
    }
    expect(listing.files.map((f) => f.name).sort()).toEqual(['renamed copy.docx', 'renamed.docx'])
    const created = (await core.invoke(HOME_CHANNELS.createFolder, [saveDir, 'sub'])) as {
      ok: boolean
    }
    expect(created.ok).toBe(true)
    const renamedFolder = (await core.invoke(HOME_CHANNELS.renameFolder, [
      join(saveDir, 'sub'),
      'sub2',
    ])) as { ok: boolean; path?: string }
    expect(renamedFolder.ok).toBe(true)
    const movedResult = (await core.invoke(HOME_CHANNELS.movePaths, [
      [join(saveDir, 'renamed.docx')],
      join(saveDir, 'sub2'),
      'keepBoth',
    ])) as { moved: Array<{ from: string; to: string }> }
    expect(movedResult.moved).toHaveLength(1)

    // deleting goes through the injected trash hook and drops library records
    const locked = join(saveDir, 'locked.docx')
    writeFileSync(locked, 'locked')
    library.recordRecentFile(locked)
    await core.invoke(HOME_CHANNELS.toggleStar, locked)
    await core.invoke(HOME_CHANNELS.deleteFiles, [locked, join(saveDir, 'renamed copy.docx')])
    expect(library.readRecentFiles()).toContain(locked)
    expect(library.readStarredFiles()).toContain(locked)
    expect(trashed).toContain(join(saveDir, 'renamed copy.docx'))
    expect(library.readRecentFiles()).not.toContain(join(saveDir, 'renamed copy.docx'))

    // star prompt respects the dev preview hook and resolves on action
    expect(home.starPrompt.shouldShow().show).toBe(false)
    home.starPrompt.action('starred')
    expect(home.starPrompt.read().resolved).toBe(true)
  })
})

describe('account / github / mcp services', () => {
  it('routes login and retry to the requesting tab until sign-in completes', async () => {
    const core = createBackendCore()
    const urls: string[] = []
    let progress!: (event: AccountLoginEvent) => void
    registerAccountService(core, {
      loadAuth: () => false,
      loginInfo: async () => null,
      logout: async () => {},
      startLogin: (notify) => { progress = notify; return true },
      openExternal: () => { throw new Error('Unexpected host browser') },
    })
    const tab = { transport: 'web' as const, senderId: 4,
      openExternal: (url: string) => { urls.push(url) } }
    await core.invoke(HOME_CHANNELS.accountLogin, undefined, tab)
    progress({ phase: 'url', url: 'https://example.org/start' })
    progress({ phase: 'url', url: 'https://example.org/updated' })
    await core.invoke(HOME_CHANNELS.accountLoginOpenUrl, undefined, { ...tab, senderId: 5 })
    expect(urls).toEqual(['https://example.org/start'])
    await core.invoke(HOME_CHANNELS.accountLoginOpenUrl, undefined, tab)
    progress({ phase: 'success' })
    await core.invoke(HOME_CHANNELS.accountLoginOpenUrl, undefined, tab)
    expect(urls).toEqual(['https://example.org/start', 'https://example.org/updated'])
  })

  it('exposes account status and logout through the core', async () => {
    const core = createBackendCore()
    let loggedIn = true
    let cleared = false
    registerAccountService(core, {
      loadAuth: () => loggedIn,
      loginInfo: async () => ({ email: 'a@b.c', creditBalance: 3 }),
      logout: async () => {
        loggedIn = false
      },
      onAfterLogout: () => {
        cleared = true
      },
    })
    expect(await core.invoke(HOME_CHANNELS.accountStatus)).toEqual({
      loggedIn: true,
      email: 'a@b.c',
      creditBalance: 3,
    })
    await core.invoke(HOME_CHANNELS.accountLogout)
    expect(cleared).toBe(true)
    expect(await core.invoke(HOME_CHANNELS.accountStatus)).toEqual({ loggedIn: false })
  })

  it('caches the GitHub stargazer count', async () => {
    let calls = 0
    const service = createGithubStarsService({
      fetchImpl: (async () => {
        calls++
        return { ok: true, json: async () => ({ stargazers_count: 42 }) } as Response
      }) as typeof fetch,
    })
    const core = createBackendCore()
    registerGithubStars(core, service)
    expect(await core.invoke(HOME_CHANNELS.githubStars)).toBe(42)
    expect(await core.invoke(HOME_CHANNELS.githubStars)).toBe(42)
    expect(calls).toBe(1)
  })

  it('validates and persists MCP settings and routes logs', async () => {
    const settingsPath = join(dir, 'app-settings.json')
    const runtime: McpRuntime = {
      status: () => ({
        running: true,
        enabled: true,
        port: 4000,
        background: false,
        logging: true,
        url: 'u',
        capabilities: ['docs'],
      }),
      applySettings: async (settings) => ({
        running: settings.enabled,
        enabled: settings.enabled,
        port: settings.port,
        background: settings.background,
        logging: settings.logging,
        url: null,
        capabilities: ['docs'],
      }),
      recentLogs: () => ['line'],
      clearLogs: () => {},
      revealLogFile: () => {},
      logFilePath: () => null,
      showLogFile: () => {},
    }
    const core = createBackendCore()
    registerMcpService(core, { settingsPath, runtime })
    expect(await core.invoke(HOME_CHANNELS.getMcpStatus)).toMatchObject({ running: true })
    const status = (await core.invoke(HOME_CHANNELS.setMcpSettings, {
      enabled: true,
      port: 99999,
      logging: true,
    })) as { port: number; logging: boolean }
    expect(status.port).toBe(3093)
    expect(status.logging).toBe(true)
    expect(JSON.parse(readFileSync(settingsPath, 'utf8'))).toMatchObject({
      mcpEnabled: true,
      mcpLogging: true,
    })
    expect(await core.invoke(HOME_CHANNELS.getMcpLogs)).toEqual(['line'])
  })
})

describe('project service', () => {
  it('persists and rebinds chat history through the backend core', async () => {
    const core = createBackendCore()
    const filePath = join(dir, 'workbook.xlsx')
    registerProjectService(core, {
      userDataDir: dir,
      resolveSessionPath: (context, sessionId) =>
        context.transport === 'web' && context.sessionId === 'tab-17' && sessionId === 'sheet-session' ? filePath : null,
    })

    const context = { transport: 'web' as const, sessionId: 'tab-17' }
    const ids = await core.invoke('project:resolveChat', {
      filePath: null,
      tempChatId: 'unsaved-test',
    })
    expect(ids).toMatchObject({ projectId: 'default' })

    await core.invoke('project:appendChat', {
      projectId: 'default',
      chatId: 'unsaved-test',
      role: 'user',
      text: 'Update the workbook',
    })
    const rebound = await core.invoke(
      'project:rebindChat',
      { projectId: 'default', tempChatId: 'unsaved-test', sessionId: 'sheet-session' },
      context,
    )
    expect(rebound).toMatchObject({ projectId: 'default' })
    const resolved = await core.invoke('project:resolveChat', { filePath })
    expect(resolved).toEqual(rebound)
    expect(await core.invoke('project:resolveChat', { sessionId: 'sheet-session' }, context)).toEqual(rebound)
    const moved = join(dir, 'moved.xlsx')
    await core.paths.moved(filePath, moved)
    expect(await core.invoke('project:resolveChat', { filePath: moved })).toEqual(rebound)
    expect(core.paths.tracked()).not.toContain(filePath)

    const history = await core.invoke('project:loadChat', {
      projectId: 'default',
      chatId: (rebound as { chatId: string }).chatId,
    })
    expect(history).toMatchObject([{ role: 'user', text: 'Update the workbook' }])
  })
})

describe('AI provider service', () => {
  it('reads and writes settings through the core and emits stream validation errors', async () => {
    const core = createBackendCore()
    const settingsPath = join(dir, 'ai-settings.json')
    registerAiProviderService(core, { settingsPath })

    const settings = (await core.invoke('ai:get-settings')) as Record<string, unknown>
    expect(settings.provider).toBeTruthy()

    const broadcasts: [string, unknown][] = []
    await core.invoke('ai:set-settings', settings, {
      transport: 'web',
      broadcast: (channel, payload) => broadcasts.push([channel, payload]),
    })
    expect(JSON.parse(readFileSync(settingsPath, 'utf8'))).toMatchObject({
      provider: settings.provider,
    })
    expect(broadcasts).toEqual([['ai:settings-changed', undefined]])

    const chunks: unknown[] = []
    await core.invoke(
      'ai:stream',
      { requestId: 'invalid', settings: null },
      { transport: 'web', emit: (_channel, payload) => chunks.push(payload) },
    )
    expect(chunks).toMatchObject([{ requestId: 'invalid', type: 'error' }])
  })
})

describe('editor recent service', () => {
  it('exposes shared Docs recents and existing Slides recents through the core', async () => {
    const core = createBackendCore()
    const recentPath = join(dir, 'recent.docx')
    const slidePath = join(dir, 'slides.pptx')
    writeFileSync(recentPath, 'docx')
    writeFileSync(slidePath, 'pptx')
    writeFileSync(
      join(dir, 'slides-recent.json'),
      JSON.stringify([slidePath, join(dir, 'gone.pptx')]),
    )
    const library = createLibraryStore({
      recentPath: join(dir, 'recents.json'),
      starredPath: join(dir, 'starred.json'),
      settingsPath: join(dir, 'settings.json'),
    })
    library.recordRecentFile(recentPath)
    registerEditorRecentService(core, { library, userDataDir: dir })

    expect(await core.invoke('docs:recent')).toEqual([recentPath])
    expect(await core.invoke('slides:recent')).toEqual([slidePath])
  })
})

describe('api-contract settings methods', () => {
  it('keeps settings:read/write registered on the core', async () => {
    const core = createBackendCore({ settingsPath: join(dir, 's.json') })
    await core.invoke(API_METHODS.settingsWrite, { a: 1 })
    expect(await core.invoke(API_METHODS.settingsRead)).toEqual({ a: 1 })
  })
})
