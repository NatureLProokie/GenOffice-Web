import { describe, expect, it } from 'vitest'
import { buildDocx } from '../../docx-engine/tests/helpers/build-docx'
import { docxSemanticHtml, docxSemanticMarkdown } from '../src/docx-text-export'

const structuredDocx = () =>
  buildDocx({
    bodyXml: [
      '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Quarterly report</w:t></w:r></w:p>',
      '<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Bold detail</w:t></w:r><w:r><w:t xml:space="preserve"> and ordinary text</w:t></w:r></w:p>',
    ].join(''),
    extraStylesXml:
      '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>',
  })

describe('DOCX semantic text export', () => {
  it('retains heading and inline emphasis semantics without a renderer runtime', async () => {
    const bytes = await structuredDocx()
    await expect(docxSemanticHtml(bytes)).resolves.toContain('<h1>Quarterly report</h1>')
    await expect(docxSemanticHtml(bytes)).resolves.toContain('<strong>Bold detail</strong>')
    await expect(docxSemanticMarkdown(bytes)).resolves.toContain('# Quarterly report')
    await expect(docxSemanticMarkdown(bytes)).resolves.toContain('**Bold detail**')
  })

  it('escapes document text before producing HTML', async () => {
    const bytes = await buildDocx({ bodyXml: '<w:p><w:r><w:t>2 &amp; 3 &lt; 4</w:t></w:r></w:p>' })
    await expect(docxSemanticHtml(bytes)).resolves.toContain('2 &amp; 3 &lt; 4')
  })
})
