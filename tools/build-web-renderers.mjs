// Build the same React entry points without invoking electron-vite or touching
// the desktop renderer directories. Assets must be relative to each app's URL.
import { dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { build } from 'vite'
import react from '@vitejs/plugin-react'

const root = resolve(dirname(fileURLToPath(import.meta.url)), '..')
const out = join(root, 'apps/shell/out/web-renderers')
for (const app of ['shell', 'docs', 'sheets', 'slides', 'pdf', 'markdown', 'html', 'whiteboard']) {
  const dir = join(root, 'apps', app)
  const name = app === 'shell' ? 'home' : app
  console.log('[web] Building ' + name)
  await build({
    root: join(dir, 'src/renderer'),
    configFile: app === 'shell' ? false : join(dir, 'vite.renderer.config.ts'),
    plugins: app === 'shell' ? [react()] : [],
    base: './',
    logLevel: 'warn',
    build: {
      target: 'es2022',
      outDir: join(out, name),
      emptyOutDir: true,
      reportCompressedSize: false,
      chunkSizeWarningLimit: 10000,
    },
  })
}
