import react from '@vitejs/plugin-react'
import { defineConfig } from 'electron-vite'
import { dependencies } from './package.json'

export default defineConfig({
  // Workspace dependencies ship TypeScript source, including their subpath exports.
  main: {
    build: {
      externalizeDeps: { exclude: Object.keys(dependencies).filter((name) => name.startsWith('@genoffice/')) },
    },
  },
  // Sandboxed preloads cannot require workspace or third-party packages.
  preload: { build: { externalizeDeps: false } },
  renderer: {
    plugins: [react()],
  },
})
