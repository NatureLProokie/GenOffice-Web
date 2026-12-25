// Assemble a relocatable Node distribution. Keep the relative paths used by
// the server and CLI, without any workspace links or desktop outputs.
import { cpSync, existsSync, mkdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { copyRuntimeDependencies } from '../packages/cli/collect-deps.mjs'

const root = resolve(dirname(fileURLToPath(import.meta.url)), '..')
const out = join(root, 'dist/web')
const marker = join(out, '.genoffice-web-build')
const native = 'apps/sheets/native/xlsx-engine/target/release/' +
  (process.platform === 'win32' ? 'xlsx-sidecar.exe' : 'xlsx-sidecar')
const sidecar = process.env.XLSX_SIDECAR_PATH || join(root, native)
if (!existsSync(sidecar)) {
  throw new Error('Build the Sheets xlsx-sidecar or set XLSX_SIDECAR_PATH before packaging.')
}
if (existsSync(out)) {
  if (!existsSync(marker)) throw new Error('Refusing to replace an unrelated dist/web directory')
  rmSync(out, { recursive: true, force: true })
}
mkdirSync(out, { recursive: true })
writeFileSync(marker, process.platform + '-' + process.arch + '\n')
const { version } = JSON.parse(readFileSync(join(root, 'apps/shell/package.json'), 'utf8'))
const manifest = {
  name: 'genoffice', version, private: true, type: 'module',
  scripts: { start: 'node apps/shell/out/web-server.cjs' },
}
writeFileSync(join(out, 'package.json'), JSON.stringify(manifest, null, 2) + '\n')
for (const path of [
  'apps/shell/out/web-server.cjs',
  'apps/shell/out/accounts.cjs',
  'apps/shell/out/account.js',
  'apps/shell/out/account.css',
  'apps/shell/out/extract-worker.cjs',
  'apps/shell/out/backend-assets',
  'apps/shell/out/web-renderers',
  'apps/shell/web-preloads',
  'apps/shell/package.json',
  'packages/cli/package.json',
  'packages/cli/bin',
  'packages/cli/dist/genoffice.cjs',
  'skills/genoffice',
  'skills/recommended',
  'LICENSE',
]) {
  cpSync(join(root, path), join(out, path), { recursive: true })
}
cpSync(sidecar, join(out, native))
const ocr = 'packages/pdf2docx/ocr-helper/' + (process.platform === 'darwin' ? 'vision-ocr' : 'win-ocr.exe')
if (existsSync(join(root, ocr))) cpSync(join(root, ocr), join(out, ocr))
copyRuntimeDependencies([
  'ws', 'playwright-core', '@embedpdf/pdfium', '@rhwp/core', 'harfbuzzjs', 'pdfjs-dist', 'jsdom',
], join(out, 'node_modules'))
console.log('Web distribution: ' + out)
