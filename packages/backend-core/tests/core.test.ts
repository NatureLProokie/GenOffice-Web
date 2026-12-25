import { mkdtempSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { API_METHODS, ApiError } from '@genoffice/api-contract'
import { createBackendCore } from '../src/index'

let dir: string

beforeEach(() => {
  dir = mkdtempSync(join(tmpdir(), 'backend-core-'))
})
afterEach(() => {
  rmSync(dir, { recursive: true, force: true })
})

describe('BackendCore', () => {
  it('dispatches one-way events synchronously and normalizes sync and async failures', async () => {
    const core = createBackendCore()
    const received: unknown[] = []
    core.register('test:event', (params, context) => {
      received.push([params, context.senderId])
    })
    expect(
      core.invokeSync('test:event', 'changed', { transport: 'electron', senderId: 7 }),
    ).toBeUndefined()
    expect(received).toEqual([['changed', 7]])
    expect(() => core.invokeSync('missing')).toThrow(ApiError)
    core.register('test:fail-sync', () => {
      throw new Error('sync failure')
    })
    expect(() => core.invokeSync('test:fail-sync')).toThrow(ApiError)
    core.register('test:fail-async', async () => {
      throw new Error('async failure')
    })
    await expect(core.invokeSync('test:fail-async')).rejects.toBeInstanceOf(ApiError)
    await expect(core.invoke('test:fail-sync')).rejects.toBeInstanceOf(ApiError)
  })

  it('routes methods and wraps handler failures as ApiError', async () => {
    const core = createBackendCore()
    core.register('test:echo', (params) => params)
    expect(await core.invoke('test:echo', { a: 1 })).toEqual({ a: 1 })
    await expect(core.invoke('test:missing')).rejects.toMatchObject({
      code: 'not-found',
    })

    core.register('test:fail', () => {
      throw new ApiError('permission-denied', 'no')
    })
    await expect(core.invoke('test:fail')).rejects.toMatchObject({
      code: 'permission-denied',
      message: 'no',
    })
  })
})

describe('settings methods', () => {
  it('reads and writes app settings through the core router', async () => {
    const path = join(dir, 'app-settings.json')
    const core = createBackendCore({ settingsPath: path })
    expect(await core.invoke(API_METHODS.settingsRead)).toEqual({})
    expect(await core.invoke(API_METHODS.settingsWrite, { theme: 'dark' })).toEqual({
      theme: 'dark',
    })
    expect(await core.invoke(API_METHODS.settingsRead)).toEqual({ theme: 'dark' })
    await expect(core.invoke(API_METHODS.settingsWrite, null)).rejects.toMatchObject({
      code: 'invalid-argument',
    })
  })
})

describe('knowledge-base methods', () => {
  it('lists, searches and reads only starred files', async () => {
    const starred = join(dir, 'note.txt')
    const outsider = join(dir, 'other.txt')
    writeFileSync(starred, 'alpha beta gamma')
    writeFileSync(outsider, 'secret')
    const core = createBackendCore({
      knowledgeBase: {
        starredPaths: () => [starred],
        search: () => [
          { path: starred, name: 'note.txt', ext: 'txt', snippetText: 'alpha' },
          { path: outsider, name: 'other.txt', ext: 'txt', snippetText: 'secret' },
        ],
      },
    })
    const files = (await core.invoke(API_METHODS.kbList)) as Array<{ path: string }>
    expect(files.map((f) => f.path)).toEqual([starred])

    const hits = (await core.invoke(API_METHODS.kbSearch, { q: 'alpha' })) as Array<{
      path: string
    }>
    expect(hits.map((h) => h.path)).toEqual([starred])

    const page = (await core.invoke(API_METHODS.kbRead, { path: starred, offset: 0 })) as {
      text: string
    }
    expect(page.text).toContain('alpha')
    await expect(core.invoke(API_METHODS.kbRead, { path: outsider })).rejects.toMatchObject({
      code: 'permission-denied',
    })
  })
})

describe('conversion methods', () => {
  it('runs the CLI and returns the converted bytes', async () => {
    const pdf = Buffer.from('%PDF-1.7 fake')
    const core = createBackendCore({
      conversion: {
        workDir: async () => mkdtempSync(join(tmpdir(), 'conv-work-')),
        runner: {
          run: async (args) => {
            const out = args[args.indexOf('--out') + 1]
            await writeFileSync(out, pdf)
            return {
              ok: true,
              code: 0,
              json: { status: 'ok', command: 'convert', summary: 'ok' },
              stdout: '',
              stderr: '',
            }
          },
        },
      },
    })
    const result = (await core.invoke(API_METHODS.conversionRun, {
      name: 'report.docx',
      to: 'pdf',
      bytes: Buffer.from('docx'),
    })) as { status: number; body: Uint8Array; disposition?: string }
    expect(result.status).toBe(200)
    expect(Buffer.from(result.body)).toEqual(pdf)
    expect(result.disposition).toContain('report.pdf')
  })
})
