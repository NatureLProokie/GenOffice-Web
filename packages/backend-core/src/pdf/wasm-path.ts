import { existsSync } from 'node:fs'
import { createRequire } from 'node:module'
import { dirname, join } from 'node:path'

/**
 * Runtime wasm assets live in node_modules during dev/tests but the packaged app
 * ships no node_modules (everything is bundled) — electron-builder copies them
 * into Resources/wasm instead (see apps/shell/electron-builder.cjs extraResources).
 */
const resourcesPath = (process as NodeJS.Process & { resourcesPath?: string }).resourcesPath
const packagedPath = (fileName: string) => resourcesPath
  ? join(resourcesPath, 'wasm', fileName)
  : join(process.cwd(), 'node_modules', '@embedpdf', 'pdfium', fileName)

// A supervisor may launch the standalone bundle from an unrelated directory.
// Resolve against this module; packaged Electron falls back to Resources/wasm.
const req = () => createRequire(typeof __filename === 'string' ? __filename : import.meta.url)

export function pdfiumWasmPath(): string {
  try {
    return req().resolve('@embedpdf/pdfium/pdfium.wasm')
  } catch {
    return packagedPath('pdfium.wasm')
  }
}

export function hbSubsetWasmPath(): string {
  const r = req()
  try {
    // harfbuzzjs ≤0.10 ships hb-subset.wasm at the package root with no exports map
    return r.resolve('harfbuzzjs/hb-subset.wasm')
  } catch {
    /* fall through */
  }
  try {
    // harfbuzzjs ≥1.x seals subpaths; the wasm sits next to the exported entry point
    const p = join(dirname(r.resolve('harfbuzzjs')), 'harfbuzz-subset.wasm')
    if (existsSync(p)) return p
  } catch {
    /* fall through */
  }
  return packagedPath('hb-subset.wasm')
}
