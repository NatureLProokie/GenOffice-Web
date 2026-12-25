import { isAbsolute, resolve } from 'node:path'
import type { ApiContext } from '@genoffice/api-contract'

interface PathBinding {
  path: string
  move: (target: string) => void | Promise<void>
}

/** Per-backend path subscriptions. Enumerate live editor state on demand so
 * closing a view drops its binding without retaining its transport here.
 * A binding is never a permission to rename or open the file. */
export class WorkspacePaths {
  private readonly sources = new Set<() => Iterable<PathBinding>>()
  private acceptsFolder: (dir: string) => boolean = () => false

  setFolderPolicy(accepts: (dir: string) => boolean): void {
    this.acceptsFolder = accepts
  }

  /** Only use the requested folder for a new file. Recheck the live workspace
   * at save time, even when the directory came from an existing browser URL. */
  newFileFolder(context: ApiContext): string | undefined {
    let dir = context.meta?.newFileDir
    if (context.transport === 'web') {
      if (typeof context.meta?.url !== 'string') return
      let query: URLSearchParams
      try {
        query = new URL(context.meta.url, 'http://localhost').searchParams
      } catch {
        return
      }
      if (query.get('new') !== '1' || query.get('path')) return
      dir = query.get('dir')
    }
    if (typeof dir !== 'string' || dir.length > 4096 || !isAbsolute(dir)) return
    return this.acceptsFolder(dir) ? resolve(dir) : undefined
  }

  observe(source: () => Iterable<PathBinding>): void {
    this.sources.add(source)
  }

  private *bindings() {
    for (const source of this.sources) yield* source()
  }

  tracked(): string[] {
    return [...new Set(Array.from(this.bindings(), binding => binding.path))]
  }

  async moved(from: string, to: string): Promise<void> {
    if(from===to)return
    const original=resolve(from)
    const matches = [...this.bindings()].filter(binding => resolve(binding.path)===original)
    // The move already committed. One closed view must not prevent other views
    // from switching save targets, or turn success into a failed rename.
    await Promise.all(matches.map(async binding=>{
      try{await binding.move(to)}catch(error){console.warn('[workspace] file move notification failed:',error)}
    }))
  }
}
