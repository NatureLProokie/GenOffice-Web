import { randomUUID } from 'node:crypto'
import { basename } from 'node:path'
import { z } from 'zod'
import type { ApiContext, WorkbookPickSelection, WorkbookTab } from '@genoffice/api-contract'
import type { BackendCore } from './core'
import { rendererStateKey } from './renderer-state-key'

const selection = z.object({
  pickId:z.string().min(1),sheetName:z.string().min(1),
  startRow:z.number().int().nonnegative(),endRow:z.number().int().nonnegative(),
  startColumn:z.number().int().nonnegative(),endColumn:z.number().int().nonnegative(),
  rangeType:z.number().int().optional(),
}).strict()

interface Tab {
  context: ApiContext
  sessionId:string
  path:string
  id:number
}

/** One armed pick per host. Only its target can supply a range; a closed or
 * replaced workbook cannot continue an in-flight pick for its replacement. */
export function registerWorkbookPicker(core:BackendCore, activate?:(context:ApiContext)=>void){
  const tabs=new Map<string,Tab>()
  const pending=new Map<ApiContext['transport'],{pickId:string; source:Tab; target:Tab}>()
  const tabFor=(context:ApiContext)=>tabs.get(rendererStateKey(context) ?? '')
  const cancel=(host:ApiContext['transport'],except?:Tab)=>{
    const pick=pending.get(host)
    if(!pick)return
    pending.delete(host)
    for(const tab of [pick.source,pick.target]){
      if(tab!==except && !tab.context.signal?.aborted) tab.context.emit?.('workbook:pick-cancelled',{pickId:pick.pickId})
    }
  }
  const remove=(key:string,sessionId?:string)=>{
    const tab=tabs.get(key)
    if(!tab || (sessionId!==undefined && tab.sessionId!==sessionId)) return
    tabs.delete(key)
    const pick=pending.get(tab.context.transport)
    if(pick?.source===tab || pick?.target===tab)cancel(tab.context.transport,tab)
  }
  core.register('workbook:list-tabs',(_,context)=>{
    const source=tabFor(context)
    const visible:WorkbookTab[]=[]
    if(source)for(const tab of tabs.values()){
      if(tab===source||tab.context.transport!==context.transport||tab.context.signal?.aborted)continue
      visible.push({wcId:tab.id,name:basename(tab.path),path:tab.path})
    }
    return {tabs:visible}
  })
  core.register('workbook:pick-arm',(input,context)=>{
    const {wcId}=z.object({wcId:z.number().int()}).strict().parse(input)
    const source=tabFor(context)
    const target=[...tabs.values()].find(t=>t.context.transport===context.transport && t.id===wcId)
    if(!source||!target||source===target||target.context.signal?.aborted)throw new Error('Workbook tab is no longer available.')
    cancel(context.transport)
    const pickId='pick-'+randomUUID()
    pending.set(context.transport,{source,target,pickId})
    target.context.emit?.('workbook:pick-armed',{pickId})
    return {pickId}
  })
  core.register('workbook:pick-select',(input,context)=>{
    const {rangeType,...range}=selection.parse(input)
    const result:WorkbookPickSelection=rangeType===undefined?range:{...range,rangeType}
    const pick=pending.get(context.transport)
    if(!pick||pick.target!==tabFor(context)||result.pickId!==pick.pickId)return
    pending.delete(context.transport)
    pick.source.context.emit?.('workbook:pick-selected',result)
    context.emit?.('workbook:pick-cancelled',{pickId:pick.pickId})
    activate?.(pick.source.context)
  })
  core.register('workbook:pick-cancel',(input,context)=>{
    const {pickId}=z.object({pickId:z.string().min(1)}).strict().parse(input)
    const pick=pending.get(context.transport)
    const tab=tabFor(context)
    if(pick?.pickId===pickId&&(tab===pick.source||tab===pick.target)) cancel(context.transport,tab)
  })
  return {
    rename(key:string,sessionId:string,path:string){
      const tab=tabs.get(key)
      if(tab?.sessionId===sessionId)tab.path=path
    },
    show(context:ApiContext,sessionId:string,path:string){
      const key=rendererStateKey(context)
      if(key===null||!context.emit||typeof context.senderId!=='number'||context.signal?.aborted)return
      const previous=tabs.get(key)
      if(previous?.sessionId===sessionId){previous.path=path;return}
      remove(key)
      tabs.set(key,{id:context.senderId,context,sessionId,path})
    },
    remove,
  }
}
