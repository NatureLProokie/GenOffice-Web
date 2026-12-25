import { mkdirSync, mkdtempSync, realpathSync, rmSync, symlinkSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { parseArgs } from '../src/args'
import { convertCommand } from '../src/commands/convert'
import { EXIT } from '../src/result'

const run = async (argv: string[], cwd: string) => {
  const ctx = { cwd, env: { ...process.env, GENOFFICE_ALLOWED_ROOTS: '' }, log: () => {} }
  try {
    await convertCommand.run(parseArgs(argv, new Set(['force'])), ctx as never)
  } catch (e) {
    return e as { code?: number; reason?: string; message: string }
  }
  return null
}

describe('convert refuses to write over its own input', () => {
  it('rejects --out equal to the input even with --force, also through a symlink', async ({
    onTestFinished,
  }) => {
    const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-convert-')))
    onTestFinished(() => rmSync(dir, { recursive: true, force: true }))
    mkdirSync(join(dir, 'source'))
    const input = join('source', 'notes.md')
    writeFileSync(join(dir, input), '# hi')
    // A junction exercises realpath on Windows without requiring developer mode.
    const alias = process.platform === 'win32' ? join('alias', 'notes.md') : 'alias.md'
    if (process.platform === 'win32')
      symlinkSync(join(dir, 'source'), join(dir, 'alias'), 'junction')
    else symlinkSync(join(dir, input), join(dir, alias))
    const direct = await run([input, '--to', 'html', '--out', input, '--force'], dir)
    expect(direct).toMatchObject({ code: EXIT.usage, reason: 'invalid_argument' })
    const viaLink = await run([input, '--to', 'html', '--out', alias, '--force'], dir)
    expect(viaLink).toMatchObject({ code: EXIT.usage, reason: 'invalid_argument' })
  })
})
