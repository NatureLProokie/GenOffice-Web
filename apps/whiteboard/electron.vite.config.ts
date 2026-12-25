import react from '@vitejs/plugin-react'
import { defineConfig } from 'electron-vite'

export default defineConfig({
  // Workspace dependencies ship TypeScript source, including their subpath exports.
  main: {
    build: { externalizeDeps: false },
  },
  // Sandboxed preloads cannot require workspace or third-party packages.
  preload: { build: { externalizeDeps: false } },
  renderer: { plugins: [react()] },
})
