import {describe, expect, it} from 'vitest'
import {BackendCore} from '../src/core'
import {registerWorkbookPicker} from '../src/workbook-picker'

describe('cross-workbook picking',()=>{
  it('sends the armed range only to its requester, cancels on replacement, and isolates hosts',async()=>{
    const core=new BackendCore()
    const events:unknown[]=[]
    const picker=registerWorkbookPicker(core,ctx=>events.push(['focus',ctx.senderId]))
    const tab=(senderId:number,transport:'web'|'electron'='web')=>({transport,senderId,emit:(channel:string,payload:unknown)=>{events.push([transport,senderId,channel,payload])}})
    const source=tab(1),target=tab(2),other=tab(2,'electron')
    picker.show(source,'s1','/a.xlsx')
    picker.show(target,'s2','/b.xlsx')
    picker.show(other,'e2','/private.xlsx')
    expect(await core.invoke('workbook:list-tabs',undefined,source)).toEqual({tabs:[{wcId:2,path:'/b.xlsx',name:'b.xlsx'}]})
    const arm=()=>core.invoke('workbook:pick-arm',{wcId:2},source) as Promise<{pickId:string}>
    const pick=await arm()
    const selection={...pick,sheetName:'Data',startColumn:1,endColumn:2,startRow:4,endRow:4}
    for(const sender of [source,other,target,target]) await core.invoke('workbook:pick-select',selection,sender)
    expect(events).toEqual([['web',2,'workbook:pick-armed',pick],['web',1,'workbook:pick-selected',selection],['web',2,'workbook:pick-cancelled',pick],['focus',1]])
    const next=await arm()
    picker.remove('web:2','merge-source')
    expect(events.at(-1)).toEqual(['web',2,'workbook:pick-armed',next])
    picker.remove('web:2','s2')
    expect(events.at(-1)).toEqual(['web',1,'workbook:pick-cancelled',next])
    expect(await core.invoke('workbook:list-tabs',undefined,source)).toEqual({tabs:[]})
  })
})
