import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { basename, extname, join } from 'node:path'
import { HEADLESS_TARGETS, headlessModuleFor } from '@genoffice/electron-utils/headless-export'
import {
  API_METHODS,
  ApiError,
  type ApiContext,
  type ConversionResult,
  type ConversionRunRequest,
} from '@genoffice/api-contract'
import type { BackendCore } from './core'

/**
 * Convert a private temporary copy of uploaded bytes. Layout-dependent targets
 * use the host's background editor when provided. The remaining CLI commands
 * work without an app binary, as does PDF text extraction in the shared service.
 */

const CONVERT_TIMEOUT_MS = 180_000

/** the CLI's exit-code convention (packages/cli/src/result.ts) mapped to HTTP */
export const CONVERSION_EXIT_STATUS: Record<number, number> = {
  0: 200,
  1: 400, // usage / rejected ops
  2: 409, // file not found / output exists / open in GUI
  3: 422, // conversion failed
  4: 503, // app not available
}

export interface CliRunOptionsLike {
  timeoutMs?: number
  cwd?: string
}

export interface CliRunOutcomeLike {
  ok: boolean
  code: number
  json?: unknown
  stdout: string
  stderr: string
}

export interface CliRunnerLike {
  run(args: string[], options?: CliRunOptionsLike): Promise<CliRunOutcomeLike>
}

export interface ConversionDeps {
  runner: CliRunnerLike
  workDir?: () => Promise<string>
  exportDocument?: (
    editor: NonNullable<ApiContext['headlessExport']>['editor'],
    input: string,
    output: string,
    signal: AbortSignal | undefined,
    format: NonNullable<ApiContext['headlessExport']>['format'],
  ) => Promise<void>
}

/** strip path components from a client-supplied upload name */
export function sanitizeUploadName(name: unknown): string | null {
  if (typeof name !== 'string' || !name) return null
  const base = basename(name).trim()
  if (!base || base.length > 255 || base.includes('\0') || /^[\s.]+$/.test(base)) return null
  return base
}

function bytesOf(raw: unknown): Buffer {
  if (typeof raw === 'string') return Buffer.from(raw, 'utf8')
  if (Buffer.isBuffer(raw)) return raw
  if (raw instanceof Uint8Array) return Buffer.from(raw)
  if (raw instanceof ArrayBuffer) return Buffer.from(new Uint8Array(raw))
  if (ArrayBuffer.isView(raw)) {
    const view = raw as ArrayBufferView
    return Buffer.from(new Uint8Array(view.buffer, view.byteOffset, view.byteLength))
  }
  throw new ApiError('invalid-argument', 'bytes must be binary data')
}

function requireUploadName(name: unknown): string {
  const clean = sanitizeUploadName(name)
  if (!clean || extname(clean) === '') {
    throw new ApiError('invalid-argument', '?name=<file.ext> with an extension is required')
  }
  return clean
}

function attachment(filename: string): string {
  const encoded = encodeURIComponent(filename).replace(
    /['()*]/g,
    (char) => '%' + char.charCodeAt(0).toString(16).toUpperCase(),
  )
  return "attachment; filename*=UTF-8''" + encoded
}

export async function convertUpload(
  deps: ConversionDeps,
  name: string,
  to: string | null,
  bytes: Buffer,
  signal?: AbortSignal,
): Promise<ConversionResult> {
  const clean = requireUploadName(name)
  if (!to || !/^[\w-]+$/.test(to)) {
    return {
      status: 400,
      contentType: 'application/json',
      body: '{"error":"missing or invalid ?to=<fmt>"}',
    }
  }
  const dir = await (deps.workDir ? deps.workDir() : mkdtemp(join(tmpdir(), 'genoffice-api-')))
  try {
    const input = join(dir, clean)
    await writeFile(input, bytes)
    const output = join(dir, `${basename(clean, extname(clean))}.${to}`)
    const editor = headlessModuleFor(input)
    const format = to.toLowerCase()
    let converted: Uint8Array
    signal?.throwIfAborted()
    if (extname(input).toLowerCase() === '.pdf' && format === 'html') {
      const { convertPdfOfficeBytes } = await import('./pdf/office-conversion')
      const result = await convertPdfOfficeBytes(bytes, 'html')
      if (!result.ok) throw new Error(result.error)
      converted = result.bytes
    } else if (
      deps.exportDocument &&
      editor &&
      (format === 'pdf' || format === 'docx' || format === 'html') &&
      HEADLESS_TARGETS[editor].includes(format)
    ) {
      await deps.exportDocument(editor, input, output, signal, format)
      converted = await readFile(output)
    } else {
      const outcome = await deps.runner.run(
        ['convert', input, '--to', to, '--out', output, '--force', '--json'],
        { timeoutMs: CONVERT_TIMEOUT_MS, cwd: dir },
      )
      const json = outcome.json as { status?: string } | undefined
      if (!outcome.ok || json?.status !== 'ok') {
        return {
          status: CONVERSION_EXIT_STATUS[outcome.code] ?? 500,
          contentType: 'application/json',
          body: outcome.json
            ? JSON.stringify(outcome.json)
            : JSON.stringify({
                status: 'error',
                code: outcome.code,
                message: outcome.stderr.slice(0, 2000) || 'conversion failed',
              }),
        }
      }
      converted = await readFile(output)
    }
    return {
      status: 200,
      contentType: 'application/octet-stream',
      body: converted,
      disposition: attachment(basename(output)),
    }
  } catch (error) {
    return {
      status: CONVERSION_EXIT_STATUS[3],
      contentType: 'application/json',
      body: JSON.stringify({
        status: 'error',
        code: 3,
        message: error instanceof Error ? error.message : 'conversion failed',
      }),
    }
  } finally {
    await rm(dir, { recursive: true, force: true, maxRetries: 3 })
  }
}

/** run one CLI info/read-style command over uploaded document bytes */
export async function inspectUpload(
  deps: ConversionDeps,
  name: string,
  bytes: Buffer,
): Promise<ConversionResult> {
  const clean = requireUploadName(name)
  const dir = await (deps.workDir ? deps.workDir() : mkdtemp(join(tmpdir(), 'genoffice-api-')))
  try {
    const input = join(dir, clean)
    await writeFile(input, bytes)
    const outcome = await deps.runner.run(['info', input, '--json'], { cwd: dir })
    const status = outcome.ok ? 200 : (CONVERSION_EXIT_STATUS[outcome.code] ?? 500)
    return {
      status,
      contentType: 'application/json',
      body:
        outcome.stdout ||
        JSON.stringify({
          status: 'error',
          code: outcome.code,
          message: outcome.stderr.slice(0, 2000),
        }),
    }
  } finally {
    await rm(dir, { recursive: true, force: true })
  }
}

export function registerConversion(core: BackendCore, deps: ConversionDeps): void {
  core.register(API_METHODS.conversionRun, async (raw, context) => {
    const req = (raw && typeof raw === 'object' ? raw : {}) as Partial<ConversionRunRequest>
    return convertUpload(
      deps,
      typeof req.name === 'string' ? req.name : '',
      typeof req.to === 'string' ? req.to : null,
      bytesOf(req.bytes),
      context.signal,
    )
  })

  core.register(API_METHODS.conversionInfo, async (raw) => {
    const req = (raw && typeof raw === 'object' ? raw : {}) as { name?: unknown; bytes?: unknown }
    return inspectUpload(deps, typeof req.name === 'string' ? req.name : '', bytesOf(req.bytes))
  })
}
