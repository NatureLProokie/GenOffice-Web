// @vitest-environment node
import { mkdtemp, readFile, readdir, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { expect, it, vi } from 'vitest'
import { createBlankPptx, openPptx, savePptxToFile } from '@genoffice/pptx-engine'
import { writeDeckFile } from '@genoffice/backend-core/slides-storage'

vi.mock('@genoffice/pptx-engine', async (load) => {
  const engine = await load<typeof import('@genoffice/pptx-engine')>()
  return { ...engine, savePptxToFile: vi.fn(engine.savePptxToFile) }
})

it('preserves the last readable deck and dirty state when streaming fails, then allows retry', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'slides-stream-'))
  try {
    const path = join(dir, 'deck.pptx')
    const bytes = await createBlankPptx()
    await writeFile(path,bytes)
    const session = { path, opened:await openPptx(bytes),dirty:true,fitWidthPx:1280,undoStack:[],redoStack:[] }
    vi.mocked(savePptxToFile).mockImplementationOnce(async (_opened, tmp) => {
      await writeFile(tmp,'partial zip')
      throw new Error('out of space')
    })
    await expect(writeDeckFile(session,path)).rejects.toThrow('out of space')
    expect(await readFile(path)).toEqual(Buffer.from(bytes))
    expect(await readdir(dir)).toEqual(['deck.pptx'])
    expect(session.dirty).toBe(true)
    await writeDeckFile(session,path)
    expect(session.dirty).toBe(false)
    expect((await openPptx(await readFile(path))).deck.slides).toHaveLength(1)
  } finally {
    await rm(dir,{recursive:true,force:true})
  }
})
