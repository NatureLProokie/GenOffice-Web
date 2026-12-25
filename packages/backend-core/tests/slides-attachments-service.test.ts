import { existsSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { createPathGrants } from '@genoffice/electron-utils/path-grants'
import { BackendCore } from '../src/core'
import { registerSlidesAttachmentsService } from '../src/slides-attachments-service'

let dir: string
beforeEach(() => { dir = mkdtempSync(join(tmpdir(), 'slides-attachments-')) })
afterEach(() => rmSync(dir, {recursive:true, force:true}))

describe.each(['electron','web'] as const)('Slides attachment grants (%s)', transport => {
  it('only reads dropped files and neighbours of the current deck for that view', async () => {
    const core = new BackendCore()
    const grants = createPathGrants()
    let deck: string | undefined
    registerSlidesAttachmentsService(core, {
      userDataDir: dir,
      activePath: ctx => ctx.senderId === 7 ? deck : undefined,
      canReadPath: (ctx, path) => grants.has(ctx.senderId!, path),
    })
    const file = join(dir, 'notes.txt')
    writeFileSync(file, 'Deck notes')
    const read = (senderId: number) => core.invoke('slides:files-read', [file, 0, 100], { transport, senderId })
    await expect(core.invoke('slides:files-add', [file], {transport, senderId:7})).resolves.toMatchObject({accepted:[]})
    await expect(read(7)).resolves.toMatchObject({ok:false})
    grants.grant(7, [file])
    await expect(read(7)).resolves.toMatchObject({ok:true,text:'Deck notes'})
    await expect(read(8)).resolves.toMatchObject({ok:false})
    grants.release(7)
    deck = join(dir, 'presentation.pptx')
    await expect(read(7)).resolves.toMatchObject({ok:true})
    deck = join(dir, 'other', 'presentation.pptx')
    await expect(read(7)).resolves.toMatchObject({ok:false})
  })

  it('bounds pastes before writing and drops image grants when the renderer closes', async () => {
    const core = new BackendCore()
    registerSlidesAttachmentsService(core, {userDataDir:dir})
    const tab = new AbortController()
    const context = {transport, senderId:7, signal:tab.signal}
    const paste = (data:Uint8Array, ext:string) => core.invoke('slides:files-add-pasted-image', [data,ext], context)
    await expect(paste(new Uint8Array(5*1024*1024+1), 'png')).resolves.toMatchObject({accepted:[]})
    await expect(paste(new Uint8Array([1]), 'txt')).resolves.toMatchObject({accepted:[]})
    expect(existsSync(join(dir, 'slides-pasted'))).toBe(false)
    const base64 = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=='
    const {accepted} = await paste(Buffer.from(base64,'base64'),'png') as {accepted:{path:string}[]}
    const path = accepted[0]!.path
    await expect(core.invoke('slides:files-read-image',path,context)).resolves.toMatchObject({ok:true,base64})
    tab.abort()
    await expect(core.invoke('slides:files-read-image',path,{transport,senderId:7})).resolves.toMatchObject({ok:false})
  })
})
