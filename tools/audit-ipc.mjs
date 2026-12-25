import { readdirSync } from 'node:fs'
import { dirname, join, relative, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import ts from 'typescript'

const root = resolve(dirname(fileURLToPath(import.meta.url)), '..')
const apps = ['docs', 'sheets', 'slides', 'pdf', 'markdown', 'html', 'whiteboard', 'shell']

function sourceFiles(directory) {
  return readdirSync(directory, { withFileTypes: true }).flatMap((entry) => {
    const path = join(directory, entry.name)
    if (entry.isDirectory()) return sourceFiles(path)
    return /\.tsx?$/.test(entry.name) ? [path] : []
  })
}

const preloads = [
  ...apps.flatMap((app) => sourceFiles(join(root, 'apps', app, 'src', 'preload'))),
  ...sourceFiles(join(root, 'packages', 'electron-utils', 'src')),
]
const mains = apps.flatMap((app) => sourceFiles(join(root, 'apps', app, 'src', 'main')))
const services = sourceFiles(join(root, 'packages', 'backend-core', 'src'))
const contractPath = join(root, 'packages', 'api-contract', 'src', 'contract.ts')
const program = ts.createProgram([...preloads, ...mains, ...services, contractPath], {
  target: ts.ScriptTarget.ES2022,
  module: ts.ModuleKind.ESNext,
  moduleResolution: ts.ModuleResolutionKind.Bundler,
  jsx: ts.JsxEmit.Preserve,
  allowImportingTsExtensions: true,
  skipLibCheck: true,
  noEmit: true,
})
const checker = program.getTypeChecker()

function stringLiterals(type) {
  if (type.isStringLiteral()) return [type.value]
  return type.isUnion() ? type.types.flatMap(stringLiterals) : []
}

function channelsAtCalls(files, matches) {
  const channels = new Map()
  const unresolved = []
  for (const path of files) {
    const source = program.getSourceFile(path)
    if (!source) throw new Error(`Missing TypeScript source ` + path)
    function visit(node) {
      if (ts.isCallExpression(node) && matches(node.expression, node)) {
        const argument = node.arguments[0]
        const names = argument ? stringLiterals(checker.getTypeAtLocation(argument)) : []
        const line = source.getLineAndCharacterOfPosition(node.getStart()).line + 1
        const location = relative(root, path).replaceAll('\\', '/') + ':' + line
        if (names.length === 0) unresolved.push(location)
        for (const name of names) channels.set(name, [...(channels.get(name) ?? []), location])
      }
      ts.forEachChild(node, visit)
    }
    visit(source)
  }
  return { channels, unresolved }
}

const requests = channelsAtCalls(
  preloads,
  (expression) =>
    ts.isPropertyAccessExpression(expression) &&
    expression.expression.getText() === 'ipcRenderer' &&
    expression.name.text === 'invoke',
)
const events = channelsAtCalls(
  preloads,
  (expression) =>
    ts.isPropertyAccessExpression(expression) &&
    expression.expression.getText() === 'ipcRenderer' &&
    ['send', 'sendSync'].includes(expression.name.text),
)
const handlers = channelsAtCalls(
  services,
  (expression) =>
    ts.isPropertyAccessExpression(expression) &&
    expression.expression.getText() === 'core' &&
    expression.name.text === 'register',
)
const hostHandlers = channelsAtCalls(
  mains,
  (expression) =>
    (ts.isPropertyAccessExpression(expression) &&
      expression.expression.getText() === 'ipcMain' &&
      ['handle', 'on'].includes(expression.name.text)) ||
    (ts.isIdentifier(expression) && /register.*Handler/i.test(expression.text)),
)

for (const [channel, locations] of [...requests.channels].sort(([a], [b]) => a.localeCompare(b))) {
  if (!handlers.channels.has(channel))
    console.log(
      (hostHandlers.channels.has(channel) ? 'host   ' : 'invoke ') +
        channel +
        '  ' +
        locations.join(', '),
    )
}
for (const [channel, locations] of [...events.channels].sort(([a], [b]) => a.localeCompare(b))) {
  if (!handlers.channels.has(channel))
    console.log(
      (hostHandlers.channels.has(channel) ? 'host   ' : 'event  ') +
        channel +
        '  ' +
        locations.join(', '),
    )
}
const unmatchedInvokes = [...requests.channels.keys()].filter(
  (channel) => !handlers.channels.has(channel) && !hostHandlers.channels.has(channel),
).length
const unmatchedEvents = [...events.channels.keys()].filter(
  (channel) => !handlers.channels.has(channel) && !hostHandlers.channels.has(channel),
).length
const hostCovered = [...new Set([...requests.channels.keys(), ...events.channels.keys()])].filter(
  (channel) => !handlers.channels.has(channel) && hostHandlers.channels.has(channel),
).length
const coreHostOverlap = [
  ...new Set([...requests.channels.keys(), ...events.channels.keys()]),
].filter((channel) => handlers.channels.has(channel) && hostHandlers.channels.has(channel))
console.log(
  'Invokes ' +
    requests.channels.size +
    ', unmatched ' +
    unmatchedInvokes +
    '; one-way events ' +
    events.channels.size +
    ', unmatched ' +
    unmatchedEvents +
    ', host handled ' +
    hostCovered +
    '; core methods ' +
    handlers.channels.size +
    '; core/host overlap ' +
    coreHostOverlap.length,
)
for (const channel of coreHostOverlap.sort()) {
  console.log(
    'overlap ' +
      channel +
      '  core: ' +
      handlers.channels.get(channel).join(', ') +
      '; host: ' +
      hostHandlers.channels.get(channel).join(', '),
  )
}
for (const location of [...requests.unresolved, ...events.unresolved, ...handlers.unresolved])
  console.log('Unresolved channel ' + location)
// A new handler must not silently count as a completed migration just because
// it has an Electron registration. Review additions by host responsibility.
const hostOnly = [
  /^(?:win|tabs|update|pdf-password|web-share):/,
  /^(?:ai:open-(?:model|skills)-settings|home:(?:open-help|reveal-path)|app:(?:open-dropped-files|user-file-paths-seen))$/,
  /^(?:docs|slides|pdf|workbook):(?:print|print-file|print-imposed|printer-duplex|printer-options|printers|list-printers)$/,
  /^docs:(?:capture-window|collect-print-garbage|context-menu-arm|context-menu-claim|doc-key-overrides|paste-plain-armed)$/,
  /^sheets:(?:append-copy-emf|copy-emf-available)$/,
  /^slides:(?:audience-ready|audience-nav|capture-screen-source|microphone-access|native-clipboard|presenter-(?:end|start|swap|ink|sync)|screen-sources|show-character-viewer|show-fullscreen|autosave-pref|external-picture-result)$/,
  /^(?:docs|html|markdown|pdf|sheets|slides|workbook):(?:dirty-changed|close-save-result|headless-export-done|command-state|mcp-ready|mcp-result|provisional-title|read-text-result|save-request-ack|pending-edits|recovery-prompt-reply)$/,
]
const unknownHost = [...new Set([...requests.channels.keys(), ...events.channels.keys()])].filter(
  (channel) => !handlers.channels.has(channel) && !hostOnly.some((rule) => rule.test(channel)),
)
if (unknownHost.length) {
  console.error('Unclassified host operations:', unknownHost)
  process.exitCode = 1
}
const modules = [
  ...services,
  ...sourceFiles(join(root, 'packages', 'api-contract', 'src')),
  ...sourceFiles(join(root, 'packages', 'backend-adapter-web', 'src')),
]
for (const path of modules) {
  const source =
    program.getSourceFile(path) ??
    ts.createSourceFile(path, ts.sys.readFile(path), ts.ScriptTarget.Latest, true)
  function visitImport(node) {
    const specifier =
      ts.isImportDeclaration(node) || ts.isExportDeclaration(node)
        ? node.moduleSpecifier
        : ts.isCallExpression(node) &&
            (node.expression.kind === ts.SyntaxKind.ImportKeyword ||
              node.expression.getText(source) === 'require')
          ? node.arguments[0]
          : undefined
    if (
      specifier &&
      ts.isStringLiteral(specifier) &&
      /^(?:electron(?:\/.*)?|@genoffice\/(?:electron-utils|backend-adapter-electron|ui)|react(?:-dom)?(?:\/.*)?)$|(?:^|\/)apps\/[^/]+\/src\/(?:main|renderer|preload)\//.test(
        specifier.text,
      )
    ) {
      console.error('Host import in shared package:', relative(root, path), specifier.text)
      process.exitCode = 1
    }
    ts.forEachChild(node, visitImport)
  }
  visitImport(source)
}

const contract = program
  .getSourceFile(contractPath)
  .statements.find((node) => ts.isInterfaceDeclaration(node) && node.name.text === 'ApiContract')
if (!contract) throw new Error('Missing ApiContract')
const declared = new Set(
  checker
    .getTypeAtLocation(contract)
    .getProperties()
    .map((p) => p.name),
)
const undeclared = [...handlers.channels.keys()].filter((id) => !declared.has(id)).sort()
const unregistered = [...declared].filter((id) => !handlers.channels.has(id)).sort()
console.log(
  'Contract ' + declared.size + '; undeclared ' + undeclared.length + ': ' + undeclared.join(', '),
)
console.log('Not registered ' + unregistered.length + ': ' + unregistered.join(', '))
if (
  unmatchedInvokes ||
  unmatchedEvents ||
  coreHostOverlap.length ||
  undeclared.length ||
  unregistered.length ||
  requests.unresolved.length ||
  events.unresolved.length ||
  handlers.unresolved.length
)
  process.exitCode = 1
const webOnly = process.argv.includes('--web-runtime')
if (webOnly || process.argv.includes('--runtime')) {
  const { auditRunningHosts } = await import('./audit-running-hosts.mjs')
  await auditRunningHosts(root, declared, events.channels, { webOnly })
}
