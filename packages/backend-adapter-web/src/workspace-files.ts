import { randomUUID } from 'node:crypto'
import type { IncomingMessage, ServerResponse } from 'node:http'
import { basename, extname } from 'node:path'
import { pipeline } from 'node:stream/promises'
import { importWorkspaceFile, openWorkspaceDownload, UPLOAD_LIMIT, UploadTooLarge } from '@genoffice/backend-core/workspace-transfer'
import { isValidRawRenameName } from '@genoffice/backend-core/rename-validation'

/** Only an active Open dialog can accept uploads. No client-supplied output directories. */
export function workspaceFiles(roots: () => readonly string[]) {
  const pickers = new Map<string, { extensions: string[]; controller: AbortController }>()
  function begin(filters: readonly { extensions: readonly string[] }[] = []) {
    const key = randomUUID()
    const controller = new AbortController()
    pickers.set(key, { controller, extensions: filters.flatMap(f => f.extensions.map(e => e.toLowerCase())) })
    return { key, close() { controller.abort(); pickers.delete(key) } }
  }

  async function handle(req: IncomingMessage, res: ServerResponse, url: URL) {
    res.setHeader('Cache-Control', 'private, no-store')
    res.setHeader('X-Content-Type-Options', 'nosniff')
    function fail(status: number) { res.writeHead(status).end() }
    if (req.method === 'GET') {
      const path = url.searchParams.get('path') ?? ''
      const file = await openWorkspaceDownload(roots(), path).catch(() => null)
      if (!file) return fail(404)
      const name = encodeURIComponent(basename(path)).replace(/'/g, '%27')
      res.setHeader('Content-Disposition', "attachment; filename*=UTF-8''" + name)
      res.setHeader('Content-Type', 'application/octet-stream')
      await pipeline(file.createReadStream(), res).catch(() => res.destroy())
      return
    }
    if (req.method !== 'POST') return fail(405)
    const token = req.headers['x-genoffice-picker']
    const picker = typeof token === 'string' && pickers.get(token)
    if (!picker) return fail(403)
    const name = url.searchParams.get('name') ?? ''
    if (!isValidRawRenameName(name) || name.startsWith('.')) return fail(400)
    const exts = picker.extensions
    if (exts.length && !exts.includes('*') && !exts.includes(extname(name).slice(1).toLowerCase())) return fail(415)
    if (Number(req.headers['content-length']) > UPLOAD_LIMIT) return fail(413)
    const directory = roots()[0]
    if (!directory) return fail(403)
    try {
      const path = await importWorkspaceFile(directory, name, req, picker.controller.signal)
      res.writeHead(201, { 'Content-Type': 'application/json' }).end(JSON.stringify({ path }))
    } catch (error) {
      fail(error instanceof UploadTooLarge ? 413 : 500)
    }
  }
  return { begin, handle }
}
