/**
 * Builds the pure-Node (no Electron) web server into apps/shell/out/:
 *
 *   web-server.cjs       — backend-core + backend-adapter-web standalone host
 *                          serving renderer bundles, /__web preloads, /api and
 *                          the browser WebSocket bridge
 *   extract-worker.cjs   — file-index extraction worker thread entry
 *
 * Run with: node tools/build-standalone-web.mjs && node apps/shell/out/web-server.cjs
 */
import { createRequire } from 'node:module'
import { dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs'

const root = resolve(dirname(fileURLToPath(import.meta.url)), '..')
const require = createRequire(join(root, 'packages', 'cli', 'package.json'))
const esbuild = require('esbuild')

const outDir = join(root, 'apps', 'shell', 'out')
mkdirSync(outDir, { recursive: true })
const backendAssets = join(outDir, 'backend-assets')
mkdirSync(backendAssets, { recursive: true })
for (const style of ['Regular', 'Bold', 'Italic', 'BoldItalic']) {
  const file = 'Carlito-' + style + '.ttf'
  copyFileSync(join(root, 'packages', 'ui', 'src', 'fonts', file), join(backendAssets, file))
}
copyFileSync(
  join(root, 'node_modules', 'harfbuzzjs', 'dist', 'harfbuzz.wasm'),
  join(backendAssets, 'harfbuzz.wasm'),
)

const common = {
  bundle: true,
  platform: 'node',
  format: 'cjs',
  target: 'node22',
  // PDF.js and file-parse locate Node modules and standard fonts relative to this bundle.
  define: { 'import.meta.url': '__backendModuleUrl' },
  banner: { js: "const __backendModuleUrl = require('node:url').pathToFileURL(__filename).href;" },
  external: [
    'ws',
    'bufferutil',
    'utf-8-validate',
    'playwright-core',
    '@embedpdf/pdfium',
    '@rhwp/core',
  ],
  loader: { '.md': 'text' },
  plugins: [
    {
      name: 'pure-node-boundary',
      setup(build) {
        build.onResolve({ filter: /^electron(?:\/|$)/ }, ({ importer }) => ({
          errors: [{ text: 'Standalone backend cannot depend on Electron: ' + importer }],
        }))
      },
    },
    {
      name: 'raw-markdown',
      setup(build) {
        build.onResolve({ filter: /\?raw$/ }, (args) => ({
          path: resolve(args.resolveDir, args.path.replace(/\?raw$/, '')),
          namespace: 'raw-source',
        }))
        build.onLoad({ filter: /.*/, namespace: 'raw-source' }, (args) => ({
          contents: readFileSync(args.path, 'utf8'),
          loader: 'text',
        }))
      },
    },
  ],
  logLevel: 'info',
}

await esbuild.build({
  ...common,
  entryPoints: [join(root, 'apps', 'shell', 'src', 'standalone', 'accounts.ts')],
  outfile: join(outDir, 'accounts.cjs'),
})
await esbuild.build({
  entryPoints: [join(root, 'apps', 'shell', 'src', 'standalone', 'account.tsx')],
  bundle: true,
  platform: 'browser',
  jsx: 'automatic',
  target: 'es2022',
  minify: true,
  outfile: join(outDir, 'account.js'),
})

await esbuild.build({
  ...common,
  entryPoints: [join(root, 'apps', 'shell', 'src', 'standalone', 'entry.ts')],
  outfile: join(outDir, 'web-server.cjs'),
})

await esbuild.build({
  ...common,
  entryPoints: [join(root, 'packages', 'backend-core', 'src', 'file-index', 'extract-worker.ts')],
  outfile: join(outDir, 'extract-worker.cjs'),
})

console.log('standalone web server written to apps/shell/out/web-server.cjs')
