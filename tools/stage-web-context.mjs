import { execFileSync } from 'node:child_process'
import {
  copyFileSync,
  existsSync,
  lstatSync,
  mkdirSync,
  realpathSync,
  rmSync,
  writeFileSync,
} from 'node:fs'
import { dirname, isAbsolute, join, relative, resolve, sep } from 'node:path'
import { fileURLToPath } from 'node:url'

const workspace = resolve(dirname(fileURLToPath(import.meta.url)), '..')
const dist = join(workspace, 'dist')
const stage = join(dist, 'genoffice-web-stage')
const marker = '.genoffice-reviewed-stage'
const rootFiles = new Set(['package.json', 'package-lock.json', 'tsconfig.base.json', 'LICENSE'])
const buildTools = new Set([
  'tools/build-standalone-web.mjs',
  'tools/build-web-preloads.mjs',
  'tools/build-web-renderers.mjs',
  'tools/package-standalone-web.mjs',
])

function insideDist(path) {
  const realDist = realpathSync(dist)
  const target = existsSync(path) ? realpathSync(path) : resolve(path)
  if (!target.startsWith(realDist + sep) || target === realDist) {
    throw new Error('Refusing a Web stage path outside dist: ' + target)
  }
  return target
}

if (process.argv.includes('--clean') && !existsSync(dist)) process.exit(0)
mkdirSync(dist, { recursive: true })
const stagePath = insideDist(stage)
const archivePath = join(stagePath, '.genoffice-head.tar')

if (process.argv.includes('--clean')) {
  if (!existsSync(stagePath)) process.exit(0)
  if (!lstatSync(stagePath).isDirectory() || !existsSync(join(stagePath, marker))) {
    throw new Error('Refusing to clean a directory without the GenOffice stage marker.')
  }
  rmSync(stagePath, { recursive: true, force: true })
  console.log('Removed verified Web build stage under dist.')
  process.exit(0)
}

if (existsSync(stagePath)) {
  const previousRunInProgress =
    existsSync(join(stagePath, '.genoffice-head.tar')) && existsSync(join(stagePath, '.gitignore'))
  if (!lstatSync(stagePath).isDirectory() ||
      (!existsSync(join(stagePath, marker)) && !previousRunInProgress)) {
    throw new Error('Refusing to replace a directory without the GenOffice stage marker.')
  }
  rmSync(stagePath, { recursive: true, force: true })
}
mkdirSync(stagePath, { recursive: true })
writeFileSync(join(stagePath, marker), 'GenOffice Web stage in progress')

function changedPaths() {
  const status = execFileSync('git', ['diff', '--name-status', '-z', 'HEAD'], {
    cwd: workspace,
    encoding: 'buffer',
  }).toString('utf8').split('\0')
  const changes = []
  for (let index = 0; index < status.length - 1;) {
    const kind = status[index++]
    if (!kind) break
    if (kind.startsWith('R') || kind.startsWith('C')) {
      index++
      changes.push({ kind: 'A', path: status[index++] })
    } else changes.push({ kind: kind[0], path: status[index++] })
  }
  const untracked = execFileSync('git', ['ls-files', '--others', '--exclude-standard', '-z'], {
    cwd: workspace,
    encoding: 'buffer',
  }).toString('utf8').split('\0')
  changes.push(...untracked.filter(Boolean).map((path) => ({ kind: 'A', path })))
  return changes
}

function isBuildInput(path) {
  if (!path || isAbsolute(path) || path.split('/').includes('..')) return false
  if (rootFiles.has(path) || buildTools.has(path) || path === 'packaging/docker/Dockerfile.web') {
    return true
  }
  if (!rootFiles.has(path) &&
      !/\.(?:c|cc|cpp|cjs|cts|css|gif|h|html|icns|ico|jpe?g|js|json|jsonc|m|md|mm|mjs|mts|otf|png|py|rels|rs|scss|sh|svg|swift|toml|ts|tsx|txt|wasm|webp|woff2?|xml|ya?ml)$/.test(path)) {
    return false
  }
  const segments = path.split('/')
  if (segments.some((segment) =>
    segment === '.git' || segment === 'node_modules' || segment === 'out' ||
    segment === 'dist' || segment === 'release' || segment === 'target' ||
    segment === 'e2e' || segment === 'tests' || segment === 'fixtures' ||
    segment === '.task' || segment === 'working_dir' ||
    segment.startsWith('.tmp-') || segment.startsWith('test-results'),
  )) return false
  if (path.startsWith('apps/') || path.startsWith('packages/') || path.startsWith('skills/')) {
    return true
  }
  return false
}

execFileSync('git', [
  'archive',
  '--format=tar',
  '--output',
  archivePath,
  'HEAD',
  'package.json',
  'package-lock.json',
  'tsconfig.base.json',
  'LICENSE',
  'apps',
  'packages',
  'skills',
], {
  cwd: workspace,
  stdio: 'ignore',
})
execFileSync('tar', ['-xf', archivePath, '-C', stagePath], {
  cwd: workspace,
  stdio: 'ignore',
})
rmSync(archivePath)
const overlay = new Map()
for (const change of changedPaths()) {
  if (isBuildInput(change.path)) overlay.set(change.path, change.kind)
}
overlay.set('packaging/docker/Dockerfile.web', 'A')

const manifest = [...overlay.entries()]
  .sort(([left], [right]) => left.localeCompare(right))
  .map(([path, kind]) => kind + ' ' + path)
const unreviewed = [...overlay.keys()].filter((path) => !isBuildInput(path))
if (unreviewed.length > 0) {
  throw new Error('The Web build change list contains an unreviewed path: ' + unreviewed.join(', '))
}

for (const [path, kind] of overlay) {
  const target = join(stagePath, path)
  const source = join(workspace, path)
  if (kind === 'D' || !existsSync(source)) {
    if (existsSync(target)) rmSync(target, { force: true })
    continue
  }
  if (lstatSync(source).isSymbolicLink()) {
    throw new Error('A local Web build input is a symlink and needs review: ' + path)
  }
  mkdirSync(dirname(target), { recursive: true })
  copyFileSync(source, target)
}

writeFileSync(join(stagePath, marker), 'HEAD ' + execFileSync('git', ['rev-parse', 'HEAD'], { cwd: workspace, encoding: 'utf8' }))
writeFileSync(join(stagePath, 'LOCAL-CHANGES.txt'), manifest.join('\n') + '\n')
writeFileSync(join(stagePath, '.dockerignore'), [
  '.git', '.task', 'working_dir', 'e2e', '**/node_modules', '**/out', '**/dist',
  '**/release', '**/target', '**/tests', '**/fixtures', '**/test-results*', '**/.tmp-*',
  'LOCAL-CHANGES.txt',
].join('\n') + '\n')
console.log('Staged git archive plus ' + overlay.size + ' reviewed local build inputs at ' + relative(workspace, stagePath))
