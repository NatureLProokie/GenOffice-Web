import assert from 'node:assert/strict'
import { execFileSync, spawnSync } from 'node:child_process'
import { createServer } from 'node:net'
import { once } from 'node:events'
import { setTimeout as delay } from 'node:timers/promises'
import { checkWebPages } from './smoke-web-pages.mjs'
import { checkWebConversion, checkHomeExport } from './check-web-conversion.mjs'
import { altChunkHtml, checkAltChunk } from './check-shared-docx.mjs'
import WebSocket from 'ws'

const image = process.argv[2] || 'genoffice-web:local'
const run = (args) =>
  execFileSync('docker', args, { encoding: 'utf8', stdio: ['ignore', 'pipe', 'pipe'] }).trim()
const listener = createServer()
await new Promise((resolve, reject) => {
  listener.once('error', reject)
  listener.listen(0, '127.0.0.1', resolve)
})
const address = listener.address()
if (!address || typeof address === 'string') throw new Error('Failed to choose a Docker test port.')
const publicPort = address.port
await new Promise((resolve, reject) =>
  listener.close((error) => (error ? reject(error) : resolve())),
)
const id = run([
  'run',
  '-d',
  '--rm',
  '-e',
  'GENOFFICE_WEB_HOST=localhost',
  '-e',
  'GENOFFICE_WEB_PUBLIC_PORT=' + publicPort,
  '-p',
  '127.0.0.1:' + publicPort + ':8931',
  image,
])

function details() {
  const origin = 'http://localhost:' + publicPort
  const log = run(['logs', id])
  const token = log.match(/\?token=([a-f0-9]+)/)?.[1]
  return { origin, token, log }
}

try {
  let ready
  const deadline = Date.now() + 120_000
  while (Date.now() < deadline) {
    ready = details()
    if (ready.token) {
      const response = await fetch(ready.origin + '/health', {
        headers: { Authorization: 'Bearer ' + ready.token },
      }).catch(() => null)
      if (response?.ok) break
    }
    await delay(500)
  }
  assert(ready?.token, 'Docker Web server did not report its authenticated URL')
  const health = await (
    await fetch(ready.origin + '/health', {
      headers: { Authorization: 'Bearer ' + ready.token },
    })
  ).json()
  assert.equal(health.status, 'ok')
  console.log('Docker health: ' + health.methods + ' registered RPC methods')

  await checkWebPages(ready.origin, ready.token, undefined, true)
  await checkWebConversion(ready.origin, ready.token)
  await checkHomeExport(ready.origin, ready.token)

  const chunkResponse = await fetch(ready.origin + '/api/rpc', {
    method: 'POST',
    headers: { Authorization: 'Bearer ' + ready.token, 'Content-Type': 'application/json' },
    body: JSON.stringify({ method: 'docs:altchunk-html-to-docx', params: altChunkHtml }),
    signal: AbortSignal.timeout(30_000),
  })
  assert.equal(chunkResponse.status, 200)
  const chunk = await chunkResponse.json()
  assert(chunk.ok && chunk.result?.__genofficeBytes, 'Docker Node returned no altChunk DOCX')
  checkAltChunk(Buffer.from(chunk.result.__genofficeBytes, 'base64'))
  console.log('Docker HTTP RPC: Docs altChunk table passed')

  const socket = new WebSocket(
    ready.origin.replace(/^http/, 'ws') + '/markdown/?new=1&token=' + ready.token,
    {
      origin: ready.origin,
    },
  )
  try {
    await once(socket, 'open', { signal: AbortSignal.timeout(15_000) })
    let sequence = 0
    const pending = new Map()
    socket.on('message', (data) => {
      const frame = JSON.parse(data.toString())
      if (frame.t !== 'reply') return
      const request = pending.get(frame.id)
      if (!request) return
      pending.delete(frame.id)
      if (frame.ok) request.resolve(frame.value)
      else request.reject(new Error(frame.error))
    })
    const invoke = (channel, ...args) =>
      new Promise((resolve, reject) => {
        const id = ++sequence
        const timer = setTimeout(() => {
          pending.delete(id)
          reject(new Error('Timed out waiting for ' + channel))
        }, 15_000)
        pending.set(id, {
          resolve: (value) => {
            clearTimeout(timer)
            resolve(value)
          },
          reject: (error) => {
            clearTimeout(timer)
            reject(error)
          },
        })
        socket.send(JSON.stringify({ t: 'invoke', channel, id, args }))
      })
    const saved = await invoke('markdown:save', {
      mode: 'save',
      text: '# Docker shared backend',
      suggestedName: 'docker-shared-backend',
    })
    assert(saved?.path?.endsWith('.md'), JSON.stringify(saved))
    assert.equal(await invoke('markdown:read-file', saved.path), '# Docker shared backend')
    console.log('Docker Markdown RPC: shared save and read passed')
  } finally {
    socket.terminate()
  }
} catch (error) {
  try {
    const log = run(['logs', id]).replace(/([?&]token=)[^\s&#]+/g, '$1[redacted]')
    console.error(log.slice(-8_000))
  } catch {}
  throw error
} finally {
  spawnSync('docker', ['stop', id], { stdio: 'ignore', timeout: 30_000, windowsHide: true })
}
