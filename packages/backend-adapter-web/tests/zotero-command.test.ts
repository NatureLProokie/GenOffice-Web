import { createServer } from 'node:net'
import { mkdtemp, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { expect, it } from 'vitest'
import { WebSocket } from 'ws'
import { BackendCore } from '@genoffice/backend-core/core'
import { registerZoteroCommandService } from '@genoffice/backend-core/zotero-command-service'
import {
  ZoteroWireClient,
  ZoteroFrameDecoder,
  encodeZoteroFrame,
} from '@genoffice/backend-core/zotero-wire'
import { decodeFrame, encodeFrame } from '@genoffice/api-contract/serialize'
import { startStandaloneWebServer } from '../src/standalone'

it('completes Zotero TCP commands through a standalone WebSocket renderer', async () => {
  const replies: unknown[] = []
  const sockets = new Set<import('node:net').Socket>()
  const zotero = createServer((socket) => {
    sockets.add(socket)
    socket.once('close', () => sockets.delete(socket))
    const decoder = new ZoteroFrameDecoder()
    socket.on('data', (bytes) => {
      for (const frame of decoder.push(bytes)) {
        if (frame.transactionId === 0) {
          replies.push(JSON.parse(frame.payload))
          socket.write(encodeZoteroFrame(1, JSON.stringify(['Document_getFields', []])))
        } else if (frame.transactionId === 1) {
          replies.push(JSON.parse(frame.payload))
          socket.write(encodeZoteroFrame(2, JSON.stringify(['Document_complete', []])))
        } else replies.push(JSON.parse(frame.payload))
      }
    })
  })
  await new Promise<void>((resolve) => zotero.listen(0, '127.0.0.1', resolve))
  const dir = await mkdtemp(join(tmpdir(), 'zotero-web-'))
  let handle: Awaited<ReturnType<typeof startStandaloneWebServer>> | undefined
  let ws: WebSocket | undefined
  try {
    const backend = new BackendCore()
    const port = (zotero.address() as import('node:net').AddressInfo).port
    registerZoteroCommandService(backend, {
      createClient: () => new ZoteroWireClient('127.0.0.1', port),
      timeoutMs: 1000,
    })
    handle = await startStandaloneWebServer({
      core: backend,
      staticRoots: {},
      preloadsDir: dir,
      host: '127.0.0.1',
      port: 0,
      token: 'zotero-test',
    })
    ws = new WebSocket('ws://127.0.0.1:' + handle.port + '/docs/?token=' + handle.token)
    const connected = ws
    const done = new Promise<unknown>((resolve, reject) => {
      connected.on('error', reject)
      connected.on('message', (data) => {
        const frame = decodeFrame(String(data)) as {
          t: string
          id?: number
          channel?: string
          args?: unknown[]
          ok?: boolean
          value?: unknown
        }
        if (frame.t === 'event' && frame.channel === 'zotero:request') {
          const request = frame.args![0] as { requestId: string; command: string }
          connected.send(
            encodeFrame({
              t: 'invoke',
              id: request.command === 'Document_complete' ? 3 : 2,
              channel: 'zotero:respond',
              args: [
                {
                  requestId: request.requestId,
                  ok: true,
                  result: request.command === 'Document_complete' ? null : ['field-one'],
                },
              ],
            }),
          )
        } else if (frame.t === 'reply' && frame.id === 1) {
          if (!frame.ok) reject(new Error(JSON.stringify(frame)))
          else resolve(frame.value)
        }
      })
    })
    await new Promise<void>((resolve, reject) => {
      connected.once('open', resolve)
      connected.once('error', reject)
    })
    connected.send(
      encodeFrame({ t: 'invoke', id: 1, channel: 'zotero:command', args: ['refresh'] }),
    )
    await expect(done).resolves.toEqual({ ok: true })
    expect(replies).toEqual([{ command: 'refresh', templateVersion: 1 }, ['field-one'], null])
  } finally {
    ws?.terminate()
    await handle?.close()
    for (const socket of sockets) socket.destroy()
    await new Promise<void>((resolve) => zotero.close(() => resolve()))
    await rm(dir, { recursive: true, force: true })
  }
})
