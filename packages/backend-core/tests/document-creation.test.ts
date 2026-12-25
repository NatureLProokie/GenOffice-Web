import { mkdtemp, readFile, rm } from 'node:fs/promises'
import { join } from 'node:path'
import { tmpdir } from 'node:os'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { createGeneratedDocument, sanitizeGeneratedDocumentName } from '../src/document-creation'

let dir: string
beforeEach(async () => {
  dir = await mkdtemp(join(tmpdir(), 'generated-doc-'))
})
afterEach(async () => {
  await rm(dir, { recursive: true, force: true })
})
const host = {
  defaultDirectory: () => dir,
  uniquePath: (folder: string, name: string) => join(folder, name),
}

describe('shared generated-document service', () => {
  it('sanitizes unsafe titles and writes Markdown/HTML through atomic file creation', async () => {
    expect(sanitizeGeneratedDocumentName('  ../draft:*?  ')).toBe('.._draft___')
    expect(sanitizeGeneratedDocumentName('..')).toBe('Untitled')
    const recent: string[] = []
    const mdPath = join(dir, 'Notes.md')
    await expect(
      createGeneratedDocument(
        { type: 'md', title: 'Notes', content: '# Draft' },
        {
          ...host,
          uniquePath: () => mdPath,
          onCreated: (path) => {
            recent.push(path)
          },
        },
      ),
    ).resolves.toEqual({ ok: true, path: mdPath })
    expect(await readFile(mdPath, 'utf8')).toBe('# Draft')
    expect(recent).toEqual([mdPath])

    const htmlPath = join(dir, 'page.html')
    await createGeneratedDocument(
      { type: 'html', title: 'page', content: '<h1>Hi</h1>' },
      {
        ...host,
        uniquePath: () => htmlPath,
      },
    )
    expect(await readFile(htmlPath, 'utf8')).toBe('<h1>Hi</h1>')
  })

  it('uses host editor/renderers while keeping format validation and naming shared', async () => {
    const opened: unknown[] = []
    await expect(
      createGeneratedDocument(
        { type: 'docx', title: 'Guide', content: '<p>Text</p>' },
        {
          ...host,
          createDocxInEditor: async (title, html) => {
            opened.push([title, html])
            return { ok: true }
          },
        },
      ),
    ).resolves.toEqual({ ok: true })
    expect(opened).toEqual([['Guide', '<p>Text</p>']])

    const docxPath = join(dir, 'guide.docx')
    await createGeneratedDocument(
      { type: 'docx', title: 'guide', content: '<p>Text</p>' },
      {
        ...host,
        uniquePath: () => docxPath,
        renderDocx: async (_title, html) => Buffer.from('DOCX:' + html),
      },
    )
    expect(await readFile(docxPath, 'utf8')).toBe('DOCX:<p>Text</p>')

    let printed = ''
    const pdfPath = join(dir, 'guide.pdf')
    await expect(
      createGeneratedDocument(
        { type: 'pdf', title: '<Guide>', content: '<script>bad()</script><h1>Safe</h1>' },
        {
          ...host,
          uniquePath: () => pdfPath,
          renderPdf: async (_title, html) => {
            printed = String(html)
            return Buffer.from('%PDF')
          },
        },
      ),
    ).resolves.toEqual({ ok: true, path: pdfPath })
    expect(printed).toContain('<title>_Guide_</title>')
    expect(printed).toContain('<h1>Safe</h1>')
    expect(printed).not.toContain('bad()')
    expect(await readFile(pdfPath)).toEqual(Buffer.from('%PDF'))
  })

  it('reports malformed requests, unsupported types, missing renderers, and host failures', async () => {
    await expect(createGeneratedDocument(null, host)).resolves.toEqual({
      ok: false,
      error: 'content must not be empty',
    })
    await expect(createGeneratedDocument({ type: 'xlsx', content: 'x' }, host)).resolves.toEqual({
      ok: false,
      error: 'unsupported document type',
    })
    await expect(createGeneratedDocument({ type: 'pdf', content: 'x' }, host)).resolves.toEqual({
      ok: false,
      error: 'PDF rendering is unavailable in this host.',
    })
    await expect(
      createGeneratedDocument(
        { type: 'md', content: 'x' },
        {
          ...host,
          uniquePath: () => {
            throw new Error('collision')
          },
        },
      ),
    ).resolves.toEqual({ ok: false, error: 'collision' })
  })
})
