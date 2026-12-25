import { dirname as documentDirectory } from 'node:path'
import { assetBaseHref } from '@genoffice/backend-core/html/preview-document'
import { existsSync, mkdirSync, readFileSync, statSync } from 'node:fs'
import { writeFile } from 'node:fs/promises'
import { homedir } from 'node:os'
import { dirname, join, resolve } from 'node:path'
import { randomBytes } from 'node:crypto'
import { isLang, normalizeLang, setUiLang } from '@genoffice/i18n'
import { HOME_CHANNELS } from '@genoffice/api-contract'
import {
  resolveDefaultSaveDir,
  readDefaultSaveDirSetting,
} from '@genoffice/electron-utils/default-save-dir'
import { defaultPrinterName, queryPaperSizes } from '@genoffice/electron-utils/paper-sizes'
import {
  gskLoginInfo,
  genofficeLogout,
  loadGenofficeAuth,
  startGenofficeLogin,
} from '@genoffice/ai-search'
import {
  createBackendCore,
  type ConversionDeps,
  createCliRunner,
  createDefaultAppService,
  createGithubStarsService,
  createLibraryStore,
  createPreferencesService,
  execFileRunner,
  readAppSettings,
  readExtraRoots,
  readMcpSettings,
  registerAccountService,
  registerAiProviderService,
  registerAiNamingService,
  registerDefaultApp,
  registerEditorRecentService,
  registerEditorRuntimeServices,
  registerGithubStars,
  registerHtmlRuntimeService,
  registerHomeService,
  registerIntegrationsService,
  registerUserSkillsService,
  registerMcpService,
  registerPdfRuntimeService,
  registerMarkdownRuntimeService,
  registerWhiteboardRuntimeService,
  registerProjectService,
  registerPreferences,
  registerSearchService,
  renderWorkbookPdf,
  type SearchService,
  setBundledSlidesFonts,
  setSlidesServeSystemFonts,
} from '@genoffice/backend-core'
import { createMcpRuntime } from '@genoffice/backend-core/mcp/app-mcp'
import { setSlidesHarfBuzzPath } from '@genoffice/backend-core/slides-shaped-metrics'
import {
  createGeneratedDocument,
  sanitizeGeneratedDocumentName,
} from '@genoffice/backend-core/document-creation'
import { uniquePathIn } from '@genoffice/backend-core/file-name'
import { renderObjectPreview } from '@genoffice/backend-core/object-preview'
import {
  convertHtmlToDocxInNode,
  nodeHtmlDocxHost,
  createBrowserWorkbookPdfWindow,
  createNodePdfWindow,
  createWebCompressCodec,
  createWebImageThumbnail,
  imageToPng,
  printHtmlPdf,
  renderWebHeadlessExport,
} from '@genoffice/backend-adapter-web/node-renderer'
import { startStandaloneWebServer } from '@genoffice/backend-adapter-web'
import { tm as slidesText } from '@genoffice/backend-core/slides-messages'

function defaultUserDataDir(): string {
  if (process.env.GENOFFICE_WEB_USER_DATA) return process.env.GENOFFICE_WEB_USER_DATA
  if (process.platform === 'win32') return join(process.env.APPDATA ?? homedir(), 'GenOffice')
  if (process.platform === 'darwin') {
    return join(homedir(), 'Library', 'Application Support', 'GenOffice')
  }
  return join(process.env.XDG_CONFIG_HOME ?? join(homedir(), '.config'), 'GenOffice')
}

function parseArgs(argv: string[]) {
  let host = process.env.GENOFFICE_WEB_HOST || '127.0.0.1'
  let listenHost = process.env.GENOFFICE_WEB_LISTEN_HOST || undefined
  let port = Number(process.env.GENOFFICE_WEB_PORT) || 8931
  let publicPort = process.env.GENOFFICE_WEB_PUBLIC_PORT
    ? Number(process.env.GENOFFICE_WEB_PUBLIC_PORT)
    : undefined
  let token = process.env.GENOFFICE_WEB_TOKEN || null
  for (let i = 0; i < argv.length; i++) {
    const arg = argv[i]
    if (arg === '--port' || arg === '--web-port') {
      const value = Number(argv[++i])
      if (Number.isInteger(value) && value >= 0 && value <= 65535) port = value
    } else if (arg === '--host' || arg === '--web-host') {
      host = argv[++i] || host
    } else if (arg === '--listen-host' || arg === '--web-listen-host') {
      listenHost = argv[++i] || listenHost
    } else if (arg === '--public-port' || arg === '--web-public-port') {
      publicPort = Number(argv[++i])
    } else if (arg === '--token' || arg === '--web-token') {
      const value = argv[i + 1]
      if (value && !value.startsWith('--')) {
        token = value
        i++
      } else token = randomBytes(24).toString('hex')
    }
  }
  return { host, listenHost, port, publicPort, token }
}

async function main(): Promise<void> {
  const args = parseArgs(process.argv.slice(2))
  const localEmail = process.env.GENOFFICE_LOCAL_EMAIL
  if (localEmail) {
    process.umask(0o077)
    mkdirSync(join(homedir(), 'tmp'), { recursive: true })
    mkdirSync(join(homedir(), 'Documents', 'GenOffice'), { recursive: true })
  }
  const token = args.token ?? randomBytes(24).toString('hex')
  // bundle output lives at apps/shell/out/web-server.cjs → repo root is 3 up
  const repoRoot = process.env.GENOFFICE_ROOT ?? resolve(__dirname, '..', '..', '..')
  const backendAssets = join(__dirname, 'backend-assets')
  setBundledSlidesFonts(
    Object.fromEntries(
      ['Regular', 'Bold', 'Italic', 'BoldItalic'].map((style) => [
        'Carlito-' + style,
        join(backendAssets, 'Carlito-' + style + '.ttf'),
      ]),
    ),
  )
  setSlidesHarfBuzzPath(join(backendAssets, 'harfbuzz.wasm'))
  setSlidesServeSystemFonts(true)
  const userDataDir = defaultUserDataDir()
  mkdirSync(userDataDir, { recursive: true })
  const settingsPath = join(userDataDir, 'app-settings.json')

  const defaultSaveDir = (): string =>
    resolveDefaultSaveDir(
      readDefaultSaveDirSetting(settingsPath),
      join(homedir(), 'Documents', 'GenOffice'),
    )

  const cliEntry = join(repoRoot, 'packages', 'cli', 'dist', 'genoffice.cjs')
  const sidecarName = process.platform === 'win32' ? 'xlsx-sidecar.exe' : 'xlsx-sidecar'
  const sidecar =
    process.env.XLSX_SIDECAR_PATH ||
    join(repoRoot, 'apps', 'sheets', 'native', 'xlsx-engine', 'target', 'release', sidecarName)
  const exportDocument: NonNullable<ConversionDeps['exportDocument']> = (...args) =>
    handle.exportDocument(...args)
  const runner = createCliRunner({
    executable: process.execPath,
    entry: cliEntry,
    env: existsSync(sidecar) ? { XLSX_SIDECAR_PATH: sidecar } : {},
    exportDocument,
  })

  const library = createLibraryStore({
    recentPath: join(userDataDir, 'recent.json'),
    starredPath: join(userDataDir, 'starred.json'),
    settingsPath,
  })

  let searchBackend: SearchService | null = null
  const folderRoots = () => [
    defaultSaveDir(),
    ...readExtraRoots(readAppSettings(settingsPath), defaultSaveDir()),
  ]
  const core = createBackendCore({
    settingsPath,
    conversion: { runner, exportDocument },
    knowledgeBase: {
      starredPaths: library.readStarredFiles,
      search: (q, pool) => searchBackend?.searchPool(q, pool) ?? [],
      grantMention: () => true,
      createDocument: {
        dir: defaultSaveDir,
        uniquePath: uniquePathIn,
        sanitizeBase: sanitizeGeneratedDocumentName,
        writeText: async (path, text) => {
          const { atomicWriteFile } = await import('@genoffice/backend-core')
          await atomicWriteFile(path, Buffer.from(text, 'utf8'))
        },
        markdownToDocx: async (markdown, out) => {
          const { createFileViaCli } = await import('@genoffice/backend-core')
          await createFileViaCli(runner, {
            type: 'docx',
            input: { name: 'content.md', content: markdown },
            out,
          })
        },
        recordRecent: library.recordRecentFile,
      },
    },
  })
  registerEditorRecentService(core, { library, userDataDir })
  let workspaceModel = process.env.GENOFFICE_AI_MODEL
  const sharedModel = () =>
    localEmail && workspaceModel
      ? {
          model: workspaceModel,
          baseUrl: 'http://127.0.0.1:' + process.env.GENOFFICE_AI_PORT + '/v1',
          apiKey: process.env.GENOFFICE_AI_TICKET!,
        }
      : null
  registerAiProviderService(core, {
    ...(localEmail
      ? {
          workspaceModel: sharedModel,
          messages: {
            gskNotLoggedIn: () =>
              '请在账号管理中配置共享 AI 模型，或在设置中选择已配置的个人服务商。Genspark 需要单独授权。',
          },
        }
      : {}),
    settingsPath: join(userDataDir, 'ai-settings.json'),
    onShutdown: (shutdown) => process.once('beforeExit', shutdown),
  })
  registerIntegrationsService(core, {
    settingsPath,
    userDataDir,
    downloadsDir: join(homedir(), 'Downloads'),
    cliDir: join(repoRoot, 'packages', 'cli', 'bin'),
    skillPath: join(repoRoot, 'skills', 'genoffice', 'SKILL.md'),
    cliPackageJson: join(repoRoot, 'packages', 'cli', 'package.json'),
    recommendedSkillsDir: join(repoRoot, 'skills', 'recommended'),
  })
  registerUserSkillsService(core, {
    userDataDir,
    cliRunner: () => runner,
    folderRoots,
    senderFile: (context) =>
      typeof context.meta?.url === 'string'
        ? (new URL(context.meta.url, 'http://localhost').searchParams.get('path') ?? undefined)
        : undefined,
  })

  const currentLanguage = () => {
    const saved = readAppSettings(settingsPath).language
    if (isLang(saved)) return saved
    return normalizeLang(
      process.env.GENOFFICE_LANG ?? Intl.DateTimeFormat().resolvedOptions().locale,
    )
  }

  const preferences = createPreferencesService({
    settingsPath,
    hooks: {
      getLanguage: currentLanguage,
      getDefaultSaveDir: defaultSaveDir,
      onLanguageChanged: (lang) => {
        const value = normalizeLang(lang)
        setUiLang(value)
      },
      onExcludedFoldersChanged: () => {
        home.syncFolderWatchers()
        searchBackend?.refresh()
      },
    },
  })
  registerPreferences(core, preferences)
  registerPdfRuntimeService(core, {
    userDataDir,
    defaultSaveDir,
    onAutoRenamed: (_context, from, to) => library.replaceRecentFile(from, to),
    authorName: preferences.getEffectiveAuthorName,
    locale: currentLanguage,
    platform: process.platform,
    defaultPrinterName,
    queryPaperSizes: (queue) => queryPaperSizes(queue),
    ocrPage: async (pngBase64) => {
      const { ocrPagePng } = await import('@genoffice/backend-core/pdf/ocr')
      return ocrPagePng(pngBase64)
    },
    defaultZoom: () => {
      const value = readAppSettings(settingsPath).pdfDefaultZoom
      return value === 'width' || value === 'last' || value === 'page' ? value : 'page'
    },
    createDocument: (request) =>
      createGeneratedDocument(request, {
        defaultDirectory: defaultSaveDir,
        uniquePath: uniquePathIn,
        renderDocx: async (_title, html) => {
          return convertHtmlToDocxInNode(html, null)
        },
        renderPdf: (_title, html) => printHtmlPdf(html),
        onCreated: library.recordRecentFile,
      }),
  })
  const sheetsRuntime = registerEditorRuntimeServices(core, {
    library,
    userDataDir,
    defaultSaveDir,
    canReadDocsAttachmentPath: (_context, path) => library.readStarredFiles().includes(path),
    onSheetsGeneratedFile: async (context, path) => {
      await context.openFile?.(path)
    },
    sheetsRenderPdf: (context, request) =>
      renderWorkbookPdf(request, createBrowserWorkbookPdfWindow),
    authorName: preferences.getEffectiveAuthorName,
    createDocument: async (request) => core.invoke('pdf:create-document', request),
    htmlDocx: nodeHtmlDocxHost,
    docsPdf: {
      render: async (_context, request) => {
        return printHtmlPdf(
          request.html ?? '',
          { width: request.widthTwips / 1440, height: request.heightTwips / 1440 },
          {
            marginInches: 0,
            scale: request.scale,
            resourceBaseUrl: handle.localUrl + '/docs/',
            resourceHeaders: { authorization: 'Bearer ' + token },
          },
        )
      },
    },
    docsSaveImageDialog: async (context, fileName) => {
      const picked = await context.dialog?.showSaveDialog({
        title: 'Save Image As',
        defaultPath: fileName,
        filters: [
          {
            name: fileName.split('.').pop()?.toUpperCase() ?? 'PNG',
            extensions: [fileName.split('.').pop() ?? 'png'],
          },
        ],
      })
      return picked?.canceled ? null : (picked?.filePath ?? null)
    },
    uniquePath: uniquePathIn,
    sidecarPath: sidecar,
    language: currentLanguage,
    slidesImageToPng: imageToPng,
    slidesImageCodec: createWebCompressCodec,
    slidesImageThumbnail: createWebImageThumbnail,
    slidesPdfWindow: createNodePdfWindow,
    slidesObjectPreview: (bytes, ext, signal) =>
      renderObjectPreview(bytes, ext, { exportPdf: handle.exportDocument }, signal),
    slidesObjectLabels: () => ({
      title: 'Insert Object',
      officeFiles: 'Office files',
      allFiles: 'All files',
    }),
    slidesLinkedLabels: () => ({
      save: 'Save',
      discard: "Don't Save",
      cancel: 'Cancel',
      saveMessage: (path) => 'Save ink annotations to ' + path + '?',
    }),
    slidesChartSchemeLabels: () => ({
      themeDefault: slidesText('schemeThemeDefault'),
      colorful: slidesText('schemeColorful'),
      colorful2: slidesText('schemeColorful2'),
      mono: (index) => slidesText('schemeMono', { n: index }),
    }),
  })

  registerProjectService(core, {
    userDataDir,
    resolveSessionPath: sheetsRuntime.sheets.resolvePath,
  })

  const markdownRuntime = registerMarkdownRuntimeService(core, {
    library,
    userDataDir,
    defaultSaveDir,
    printHtmlPdf,
  })
  const htmlRuntime = registerHtmlRuntimeService(core, {
    library,
    userDataDir,
    tempDir: join(userDataDir, 'temp'),
    defaultSaveDir,
    htmlDocx: nodeHtmlDocxHost,
    printPdf: (html, path) => {
      if (!path) return printHtmlPdf(html)
      const assetPath = assetBaseHref(documentDirectory(path)).replace(
        'html-asset://',
        '/__htmlasset://',
      )
      return printHtmlPdf(html, undefined, {
        resourceBaseUrl: handle.localUrl + assetPath,
        resourceHeaders: { authorization: 'Bearer ' + token },
      })
    },
  })
  const whiteboardRuntime = registerWhiteboardRuntimeService(core, {
    defaultSaveDir,
    recoveryDir: () => join(userDataDir, 'whiteboard-autosave'),
    language: currentLanguage,
    theme: () => {
      const theme = readAppSettings(settingsPath).theme
      return theme === 'dark' || theme === 'light' ? theme : 'system'
    },
    exportPdf: async (html, width, height) =>
      printHtmlPdf(html, { width: width / 96, height: height / 96 }),
  })

  const workerPath = process.env.GENOFFICE_EXTRACT_WORKER ?? join(__dirname, 'extract-worker.cjs')
  searchBackend = registerSearchService(core, {
    settingsPath,
    indexPath: join(userDataDir, 'file-index.db'),
    workerPath,
    roots: () => folderRoots().filter((root) => existsSync(root)),
    extraPaths: () => [...library.readRecentFiles(), ...library.readStarredFiles()],
    excludedFolders: () => library.readExcludedFolders(),
    starredPaths: library.readStarredFiles,
    warn: (message, error) => console.warn(message, error),
  })

  let appVersion = '0.0.0'
  try {
    appVersion = String(
      (
        JSON.parse(readFileSync(join(repoRoot, 'apps', 'shell', 'package.json'), 'utf8')) as {
          version?: string
        }
      ).version ?? appVersion,
    )
  } catch {
    // keep default
  }

  const home = registerHomeService(core, {
    library,
    appVersion,
    paths: { userDataDir, settingsPath, defaultSaveDir },
    hooks: {
      onFoldersChanged: (dirs) => handle.broadcast(HOME_CHANNELS.folderChanged, dirs),
      refreshFileIndex: () => searchBackend?.refresh(),
    },
    cliRunner: () => runner,
  })

  const defaultApp = createDefaultAppService({
    platform: process.platform,
    packaged: false,
    exePath: process.execPath,
    run: execFileRunner,
  })
  registerDefaultApp(core, defaultApp)

  registerAccountService(core, {
    workspace: localEmail
      ? {
          email: localEmail,
          role: process.env.GENOFFICE_LOCAL_ROLE === 'admin' ? 'admin' : 'member',
        }
      : undefined,
    loadAuth: () => !!loadGenofficeAuth(),
    loginInfo: gskLoginInfo,
    logout: genofficeLogout,
    onAfterLogout: () => home.clearCloudStore(),
    startLogin: startGenofficeLogin,
  })
  registerGithubStars(core, createGithubStarsService())
  registerAiNamingService(core, {
    workspaceModel: sharedModel,
    aiSettingsPath: join(userDataDir, 'ai-settings.json'),
    lang: currentLanguage,
    warn: (message, error) => console.warn(message, error),
  })

  const mcp = createMcpRuntime()
  mcp.configureMcpRuntime({
    version: appVersion,
    defaultSaveDir,
    cliRunner: runner,
    logFilePath: join(userDataDir, 'mcp-log.txt'),
  })
  registerMcpService(core, {
    settingsPath,
    runtime: {
      status: mcp.mcpStatus,
      applySettings: mcp.applyMcpSettings,
      recentLogs: mcp.getMcpRecentLogs,
      clearLogs: mcp.clearMcpLogs,
      revealLogFile: mcp.revealMcpLogFile,
      logFilePath: mcp.mcpLogFilePath,
    },
  })

  const staticRoots: Record<string, string> = {}
  const apps = ['home', 'docs', 'sheets', 'slides', 'pdf', 'markdown', 'html', 'whiteboard']
  for (const app of apps) {
    const webDir = join(__dirname, 'web-renderers', app)
    const dir = existsSync(join(webDir, 'index.html'))
      ? webDir
      : join(repoRoot, 'apps', app === 'home' ? 'shell' : app, 'out', 'renderer')
    if (existsSync(join(dir, 'index.html'))) staticRoots[app] = dir
  }

  const handle = await startStandaloneWebServer({
    fileRoots: folderRoots,
    workspaceAccounts: !!localEmail,
    core,
    staticRoots,
    preloadsDir: join(repoRoot, 'apps', 'shell', 'web-preloads'),
    host: args.host,
    listenHost: args.listenHost,
    port: args.port,
    publicPort: args.publicPort,
    token,
    renderHeadlessExport: renderWebHeadlessExport,
  })
  if (localEmail)
    process.on('message', (message: { type: string; model: string }) => {
      if (message.type !== 'workspace:model') return
      workspaceModel = message.model
      handle.broadcast('ai:settings-changed', undefined)
    })
  await mcp.startMcpFromSettings(readMcpSettings(settingsPath)).catch((error) => {
    console.error('[mcp] failed to start on boot:', error)
  })
  if (!localEmail)
    console.log(`[web] GenOffice standalone web UI: ${handle.url}/?token=${handle.token}`)
  console.log('[web] pure Node server (no Electron); token auth is always on')
  // Supervisors can wait for the real listening socket and check adapter parity.
  process.send?.({
    type: 'genoffice:ready',
    url: localEmail ? handle.localUrl : handle.url,
    methods: core.methods(),
  })
  const shutdown = () => {
    home.close()
    searchBackend?.close()
    void Promise.all([handle.close(), mcp.stopMcp()]).then(async () => {
      await sheetsRuntime.close()
      await htmlRuntime.close()
      await markdownRuntime.close()
      await whiteboardRuntime.close()
      process.exit(0)
    })
  }
  process.on('SIGINT', shutdown)
  process.on('SIGTERM', shutdown)
}

main().catch((err) => {
  console.error('[web] standalone server failed:', err)
  process.exit(1)
})
