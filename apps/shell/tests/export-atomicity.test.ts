import { mkdtempSync, readFileSync, readdirSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { describe, expect, it, vi } from 'vitest'

const mockedRename = vi.hoisted(() => vi.fn())

vi.mock('node:fs/promises', async (importOriginal) => ({
  ...(await importOriginal<typeof import('node:fs/promises')>()),
  rename: mockedRename,
}))

import { atomicCreateFile, atomicWriteFile } from '../src/main/atomic-write'

const root = join(__dirname, '../../..')
const read = (path: string) => readFileSync(join(root, path), 'utf8')
const section = (source: string, start: string, end: string) =>
  source.slice(source.indexOf(start), source.indexOf(end, source.indexOf(start)))

describe('atomic export destinations', () => {
  it('keeps an existing destination intact when a temporary write fails', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'genoffice-export-atomic-'))
    const target = join(dir, 'report.docx')
    writeFileSync(target, 'old')
    try {
      await expect(
        atomicWriteFile(target, { byteLength: -1 } as unknown as Uint8Array),
      ).rejects.toThrow()
      expect(readFileSync(target, 'utf8')).toBe('old')
      expect(readdirSync(dir)).toEqual(['report.docx'])
    } finally {
      rmSync(dir, { recursive: true, force: true })
    }
  })

  it('keeps the destination intact when publishing the temporary file fails', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'genoffice-export-rename-'))
    const target = join(dir, 'report.docx')
    writeFileSync(target, 'old')
    mockedRename.mockRejectedValue(Object.assign(new Error('busy'), { code: 'EPERM' }))
    try {
      await expect(atomicWriteFile(target, 'new')).rejects.toMatchObject({ code: 'EPERM' })
      expect(readFileSync(target, 'utf8')).toBe('old')
      expect(readdirSync(dir)).toEqual(['report.docx'])
    } finally {
      mockedRename.mockReset()
      rmSync(dir, { recursive: true, force: true })
    }
  })

  it('publishes only one complete file when two creators choose the same path', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'genoffice-export-create-'))
    const path = join(dir, 'new.pdf')
    try {
      const inputs = [Buffer.alloc(65537, 34), Buffer.alloc(131075, 90)]
      const outcomes = await Promise.allSettled(
        inputs.map((bytes) => atomicCreateFile(path, bytes)),
      )
      const winner = outcomes.findIndex((result) => result.status === 'fulfilled')
      expect(winner).toBeGreaterThanOrEqual(0)
      expect(outcomes[1 - winner]).toMatchObject({ status: 'rejected', reason: { code: 'EEXIST' } })
      expect(readFileSync(path).equals(inputs[winner]!)).toBe(true)
      expect(readdirSync(dir)).toEqual(['new.pdf'])
    } finally {
      rmSync(dir, { recursive: true, force: true })
    }
  })

  it('does not contain a direct destination-write fallback', () => {
    const source = read('packages/backend-core/src/atomic-write.ts')
    expect(source).not.toContain('await writeFile(filePath, data)')
  })

  it('publishes Docs PDF, merged PDF, images and text through temporary files', () => {
    const source = read('packages/backend-core/src/docs-pdf-service.ts')
    const text = read('packages/backend-core/src/docs-file-service.ts')
    expect(source).toContain('await atomicWriteFile(path, bytes)')
    expect(section(source, "'docs:export-pdf'", "'docs:save-merged-pdf'")).toContain(
      'await savePdf(',
    )
    expect(section(source, "'docs:save-merged-pdf'", "'docs:pick-export-images-target'")).toContain(
      'await savePdf(',
    )
    expect(source.slice(source.indexOf("'docs:write-export-image'"))).toContain(
      'await atomicWriteFile(path,',
    )
    expect(text).toContain("await atomicWriteFile(path, Buffer.from(output, 'utf8'))")
    expect(source + text).not.toMatch(/\bwriteFile(?:Sync)?\(path/)
  })

  it('publishes both single and joined Sheets PDF exports atomically', () => {
    const source = read('packages/backend-core/src/sheets-runtime-service.ts')
    expect(source).toContain('await atomicWriteFile(filePath, rendered)')
    expect(source).toContain('await atomicWriteFile(filePath, await joinPdfs(job.parts))')
    expect(source).not.toMatch(/\bwriteFile\((selection\.)?filePath/)
  })

  it('publishes converted Office formats through the same temporary file writer', () => {
    const source = section(
      read('packages/backend-core/src/pdf/runtime-service.ts'),
      "'pdf:convert-office'",
      "'pdf:cancel-office-conversion'",
    )
    expect(source).toMatch(/await atomicWriteFile\(target,\s*result.bytes\)/)
    expect(source).not.toMatch(/\bwriteFile(?:Sync)?\(target,/)
  })
})
