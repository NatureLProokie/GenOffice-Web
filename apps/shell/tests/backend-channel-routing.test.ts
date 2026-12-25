import { it, expect } from 'vitest'
import { BackendCore } from '@genoffice/backend-core/core'
import { attachElectronBackend, type ElectronIpcEventLike } from '@genoffice/backend-adapter-electron'

it('delivers editor notifications before a subsequent invoke, and stops dispatch on detach', async () => {
 const core=new BackendCore()
 const drafts = new Map<number, string>()
 core.register('html:preview-update',(text,ctx)=>{drafts.set(ctx.senderId!,String(text))})
 core.register('html:preview-info',(_params,ctx)=>drafts.get(ctx.senderId!))
 const calls=new Map<string,(event:ElectronIpcEventLike,...args:unknown[])=>unknown>()
 const events=new Map<string,(event:ElectronIpcEventLike,...args:unknown[])=>void>()
 const attached=attachElectronBackend({core,ipcMain:{
   handle:(name,fn)=>calls.set(name,fn),on:(name,fn)=>events.set(name,fn),
   removeHandler:name=>calls.delete(name),removeListener:(name,fn)=>{if(events.get(name)===fn)events.delete(name)},
 }})
 const event={sender:{id:7}}
 expect(calls.has('html:preview-update')).toBe(false)
 events.get('html:preview-update')!(event,'<p>draft</p>')
 expect(await calls.get('html:preview-info')!(event)).toBe('<p>draft</p>')
 expect(await calls.get('html:preview-info')!({sender:{id:8}})).toBeUndefined()
 attached.detach()
 expect(calls.size+events.size).toBe(0)
})
