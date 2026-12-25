import { parseDocx } from '@genoffice/docx-engine'
import type { Block, Run, TableModel } from '@genoffice/docx-engine'

function escape(value: string): string {
  return value.replace(
    /[&<>"']/g,
    (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]!,
  )
}

function safeLink(value: string): boolean {
  return /^(https?:|mailto:|#)/i.test(value)
}

function runsHtml(runs: readonly Run[]): string {
  return runs
    .filter((r) => !r.del)
    .map((r) => {
      let text = escape(r.text).replace(/\n/g, '<br>')
      if (r.bold) text = '<strong>' + text + '</strong>'
      if (r.italic) text = '<em>' + text + '</em>'
      if (r.underline) text = '<u>' + text + '</u>'
      if (r.strike) text = '<s>' + text + '</s>'
      if (r.link && safeLink(r.link.href))
        text = '<a href="' + escape(r.link.href) + '">' + text + '</a>'
      return text
    })
    .join('')
}

function tableHtml(table: TableModel): string {
  return (
    '<table>' +
    table.rows
      .map(
        (row) =>
          '<tr>' +
          row
            .filter((c) => !c.gridGap && c.vMerge !== 'continue')
            .map((cell) => {
              const content =
                cell.richParas?.map((p) => '<p>' + runsHtml(p.runs) + '</p>').join('') ??
                cell.paras.map((p) => '<p>' + escape(p) + '</p>').join('')
              return (
                '<td' +
                (cell.colSpan ? ' colspan="' + cell.colSpan + '"' : '') +
                '>' +
                content +
                (cell.nestedTables?.map(tableHtml).join('') ?? '') +
                '</td>'
              )
            })
            .join('') +
          '</tr>',
      )
      .join('') +
    '</table>'
  )
}

function blockHtml(block: Block): string {
  if (block.hidden || block.invisibleMarker) return ''
  if (block.type === 'table' && block.table) return tableHtml(block.table)
  if (
    block.type === 'image' &&
    block.imageDataUrl &&
    /^data:image\/(png|jpeg|gif|webp);base64,/i.test(block.imageDataUrl)
  ) {
    return (
      '<p><img src="' +
      escape(block.imageDataUrl) +
      '" alt="' +
      escape(block.imageAlt ?? '') +
      '"></p>'
    )
  }
  const content = block.runs ? runsHtml(block.runs) : escape(block.previewText ?? '')
  if (block.type === 'heading') {
    const level = Math.max(1, Math.min(6, block.level ?? 1))
    return '<h' + level + '>' + content + '</h' + level + '>'
  }
  if (block.type === 'listItem') {
    const tag = block.list?.kind === 'ordered' ? 'ol' : 'ul'
    return '<' + tag + '><li>' + content + '</li></' + tag + '>'
  }
  return '<p>' + content + '</p>'
}

/** Semantic export without a browser or editor runtime. Complex layout is not retained. */
export async function docxSemanticHtml(bytes: Uint8Array): Promise<string> {
  const parsed = await parseDocx(bytes)
  return parsed.blocks.map(blockHtml).join('\n')
}

function markdownText(value: string): string {
  return value.replace(/([\\`*_{}\[\]<>#+.!|~-])/g, '\\$1')
}

function runsMarkdown(runs: readonly Run[]): string {
  return runs
    .filter((r) => !r.del)
    .map((r) => {
      let text = markdownText(r.text)
      if (!text.trim()) return text
      if (r.bold) text = '**' + text + '**'
      if (r.italic) text = '*' + text + '*'
      if (r.strike) text = '~~' + text + '~~'
      if (r.link && safeLink(r.link.href))
        text = '[' + text + '](<' + r.link.href.replace(/[<>\s]/g, encodeURIComponent) + '>)'
      return text
    })
    .join('')
}

export async function docxSemanticMarkdown(bytes: Uint8Array): Promise<string> {
  const parsed = await parseDocx(bytes)
  return (
    parsed.blocks
      .filter((b) => !b.hidden && !b.invisibleMarker)
      .map((block) => {
        if (block.type === 'table' || block.type === 'image') return blockHtml(block)
        const content = block.runs
          ? runsMarkdown(block.runs)
          : markdownText(block.previewText ?? '')
        if (block.type === 'heading')
          return '#'.repeat(Math.max(1, Math.min(6, block.level ?? 1))) + ' ' + content
        if (block.type === 'listItem')
          return (
            '  '.repeat(Math.min(8, Math.max(0, block.list?.ilvl ?? 0))) +
            (block.list?.kind === 'ordered' ? '1. ' : '- ') +
            content
          )
        return content
      })
      .join('\n\n')
      .trimEnd() + '\n'
  )
}
