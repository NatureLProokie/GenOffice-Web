import assert from 'node:assert/strict'
import { randomUUID } from 'node:crypto'
import { unzipSync } from 'fflate'
import { getDocument } from 'pdfjs-dist/legacy/build/pdf.mjs'

export async function checkPdf(bytes, expected) {
  const task = getDocument({ data: new Uint8Array(bytes), useSystemFonts: true })
  try {
    const pdf = await task.promise
    const text = await (await pdf.getPage(1)).getTextContent()
    assert.match(text.items.map((item) => item.str).join(''), expected)
  } finally {
    await task.destroy()
  }
}

/** Home's AI tools stage sources privately, then publish outputs to the default directory. */
export async function checkHomeExport(origin, token) {
  const sessionId = randomUUID()
  const headers = { Authorization: 'Bearer ' + token }
  async function rpc(method, params) {
    const response = await fetch(origin + '/api/rpc', {
      method: 'POST',
      headers: { ...headers, 'Content-Type': 'application/json' },
      body: JSON.stringify({ method, params }),
      signal: AbortSignal.timeout(60_000),
    })
    const result = await response.json()
    assert(result.ok, JSON.stringify(result.error))
    return result.result
  }
  const { outDir } = await rpc('kb:cli-context', sessionId)
  const output = outDir + '/home-' + sessionId + '.pdf'
  const result = await rpc('kb:run-cli', {
    sessionId,
    args: ['convert', 'summary.md', '--to', 'pdf', '--out', output],
    files: [{ name: 'summary.md', content: '# HomeExport518' }],
  })
  assert(result.ok, result.stderr || result.stdout)
  assert.equal(result.json.detail.via, 'web-renderer')
  const file = await fetch(
    origin + '/__files?path=' + encodeURIComponent(result.json.output_path),
    {
      headers,
    },
  )
  assert.equal(file.status, 200)
  await checkPdf(await file.arrayBuffer(), /HomeExport518/)
  console.log('Home AI: staged Markdown, exported PDF and downloaded content passed')
}

/** Exercise the public upload endpoint with no GUI application or file picker. */
export async function checkWebConversion(origin, auth) {
  async function upload(url, body) {
    if (typeof auth === 'string') {
      return fetch(url, { method: 'POST', body, headers: { Authorization: 'Bearer ' + auth } })
    }
    const res = await auth.post(url, { data: body, headers: { Origin: origin }, timeout: 60000 })
    return new Response(await res.body(), { status: res.status(), headers: res.headers() })
  }
  async function convert(name, to, body) {
    const query = new URLSearchParams({ name, to })
    const response = await upload(origin + '/api/convert?' + query, body)
    const bytes = Buffer.from(await response.arrayBuffer())
    assert.equal(response.status, 200, name + ' -> ' + to + ': ' + bytes.toString('utf8', 0, 300))
    const disposition = response.headers.get('content-disposition')
    assert.match(disposition, /^attachment;/)
    assert.equal(
      decodeURIComponent(disposition.split("UTF-8''")[1]),
      name.replace(/\.[^.]+$/, '.' + to),
    )
    console.log('Standalone HTTP: ' + name + ' -> ' + to + ' (' + bytes.length + ' bytes)')
    return bytes
  }
  const text = /BrowserExport304/
  const html = '<!doctype html><html><body><p>BrowserExport304</p></body></html>'
  const docx = await convert('source.html', 'docx', html)
  assert.match(Buffer.from(unzipSync(docx)['word/document.xml']).toString(), text)
  assert.match((await convert('source.docx', 'html', docx)).toString(), text)
  const pdf = await convert('排版验证.docx', 'pdf', docx)
  await checkPdf(pdf, text)
  assert.match((await convert('source.pdf', 'html', pdf)).toString(), text)
  await checkPdf(await convert('source.html', 'pdf', html), text)
  await checkPdf(await convert('source.md', 'pdf', '# BrowserExport304'), text)
}
