import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { API_METHODS } from '@genoffice/api-contract'
import { BackendCore } from '../src/core'
import { registerDocsAttachmentsService } from '../src/docs-attachments-service'

let directory: string

beforeEach(() => {
  directory = mkdtempSync(join(tmpdir(), 'docs-attachments-'))
})

afterEach(() => {
  rmSync(directory, { recursive: true, force: true })
})

describe('Docs attachments service', () => {
  it('grants picked paths to one renderer and reads bounded text and image payloads', async () => {
    const textPath = join(directory, 'notes.txt')
    const imagePath = join(directory, 'capture.png')
    const notes = 'hello world from GenOffice'
    const imageBytes = Buffer.from('test image bytes')
    writeFileSync(textPath, notes)
    writeFileSync(imagePath, imageBytes)

    const core = new BackendCore()
    registerDocsAttachmentsService(core, { tempDir: directory })
    const controller = new AbortController()
    const context = {
      transport: 'web' as const,
      senderId: 41,
      signal: controller.signal,
      dialog: {
        showOpenDialog: async () => ({ canceled: false, filePaths: [textPath, imagePath] }),
        showSaveDialog: async () => ({ canceled: true }),
        showMessageBox: async () => ({ response: 0 }),
      },
    }

    const picked = await core.invoke(API_METHODS.filesPick, undefined, context)
    expect(picked).toMatchObject({
      accepted: [
        { path: textPath, name: 'notes.txt', ext: 'txt' },
        { path: imagePath, name: 'capture.png', ext: 'png' },
      ],
      rejected: [],
    })

    await expect(
      core.invoke(API_METHODS.filesRead, [textPath, 6, 5], context),
    ).resolves.toMatchObject({
      ok: true,
      name: 'notes.txt',
      totalChars: notes.length,
      offset: 6,
      text: 'world',
    })
    await expect(core.invoke(API_METHODS.filesRead, imagePath, context)).resolves.toMatchObject({
      ok: false,
      error: 'Image attachments have no text; the image is sent along with the user message',
    })
    await expect(core.invoke(API_METHODS.filesReadImage, imagePath, context)).resolves.toEqual({
      ok: true,
      base64: imageBytes.toString('base64'),
      mime: 'image/png',
    })

    const otherRenderer = { transport: 'web' as const, senderId: 42 }
    await expect(core.invoke(API_METHODS.filesRead, [textPath, 0, 50], otherRenderer)).resolves.toEqual({
      ok: false,
      error: 'docs: path not granted to this view',
    })
    await expect(core.invoke(API_METHODS.filesAdd, [textPath], otherRenderer)).resolves.toMatchObject({
      accepted: [],
      rejected: ['notes.txt: path not granted to this view'],
    })

    const pasted = (await core.invoke(
      API_METHODS.filesAddPastedImage, [new Uint8Array(imageBytes), 'webp'], context,
    )) as { accepted: Array<{ path: string; ext: string }> }
    expect(pasted.accepted[0]?.ext).toBe('webp')
    expect(pasted.accepted[0]?.path).toContain('genoffice-pasted')
    expect(readFileSync(pasted.accepted[0]!.path)).toEqual(imageBytes)

    controller.abort()
    await expect(core.invoke(API_METHODS.filesRead, [textPath, 0, 50], context)).resolves.toEqual({
      ok: false,
      error: 'docs: path not granted to this view',
    })
  })
})
