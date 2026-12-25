import { existsSync, readFileSync } from 'node:fs'
import {writeJsonAtomic} from '@genoffice/electron-utils/atomic-write'
import {isHeadlessMode,isHiddenExportPath} from '@genoffice/electron-utils/headless-mode'
import { join } from 'node:path'
import type { BackendCore } from './core'
import type { LibraryStore } from './library'

export interface EditorRecentServiceOptions {
  library: LibraryStore
  userDataDir: string
}

/** Slides has a separate ten-entry menu. Keep missing names until a move has
 * been propagated; the old file no longer exists when rename is called. */
export function slidesRecentStore(userDataDir:string){
  const file=join(userDataDir,'slides-recent.json')
  function paths():string[]{
    try{
      const value:unknown=JSON.parse(readFileSync(file,'utf8'))
      return Array.isArray(value)?value.filter((p):p is string=>typeof p==='string'):[]
    }catch{return []}
  }
  function write(next:string[]){
    try{writeJsonAtomic(file,[...new Set(next)].slice(0,10))}
    catch(error){console.warn('[slides] could not update recent files',error)}
  }
  const existing=()=>paths().filter(p=>existsSync(p))
  return {
    paths,existing,
    record(path:string){
      if(isHeadlessMode()||isHiddenExportPath(path))return
      const current=existing()
      if(current[0]!==path)write([path,...current])
    },
    replace(from:string,to:string){
      const current=paths()
      if(current.includes(from))write(current.map(path=>path===from?to:path))
    },
  }
}

export function registerSlidesRecent(core:BackendCore,userDataDir:string){
  const store=slidesRecentStore(userDataDir)
  if(!core.has('slides:recent'))core.register('slides:recent',store.existing)
  return store
}

/** Shared recents exposed through the app-specific editor preload channels. */
export function registerEditorRecentService(
  core: BackendCore,
  options: EditorRecentServiceOptions,
): void {
  core.register('docs:recent', () => options.library.readRecentFiles())
  registerSlidesRecent(core,options.userDataDir)
}
