import { appendFile, mkdir, readdir, readFile, rename, stat } from 'node:fs/promises'
import { join } from 'node:path'
import type { BackendCore } from './core'
import { atomicWriteFile } from './atomic-write'

export interface SlidesAiMessages {
  templateNameInvalid: string
  templateMissing(name: string): string
  templateNoSkill(name: string): string
}

export interface SlidesAiServiceOptions {
  userDataDir: string
  messages?: () => SlidesAiMessages
}

function safeTemplateName(value: unknown): string {
  return typeof value === 'string' ? value.replace(/[/\\:*?"<>|]/g, '_').slice(0, 64) : ''
}

function defaultMessages(): SlidesAiMessages {
  return {
    templateNameInvalid: 'Invalid template name',
    templateMissing: (name) => `Style template not found: ${name}`,
    templateNoSkill: (name) => `Style template has no style skill: ${name}`,
  }
}

export function registerSlidesAiService(core: BackendCore, options: SlidesAiServiceOptions): void {
  const directory = join(options.userDataDir, 'style-templates')
  const messages = () => options.messages?.() ?? defaultMessages()
  let diagnosticsQueue = Promise.resolve()

  core.register('ai:log-run-failure', (params) => {
    if (!params || typeof params !== 'object' || Array.isArray(params)) return
    const input = params as Record<string, unknown>
    if (typeof input.instruction !== 'string' || typeof input.streamed !== 'string') return
    const record = {
      ts: new Date().toISOString(),
      ...input,
      instruction: input.instruction.slice(0, 20_000),
      streamed: input.streamed.slice(0, 20_000),
      streamedChars: input.streamed.length,
    }
    diagnosticsQueue = diagnosticsQueue.then(async () => {
      const path = join(options.userDataDir, 'ai-run-failures.jsonl')
      await mkdir(options.userDataDir, { recursive: true })
      const existing = await stat(path).catch(() => null)
      if (existing && existing.size > 2_000_000) {
        await rename(path, path + '.1')
      }
      await appendFile(path, JSON.stringify(record) + '\n', 'utf8')
    }).catch(() => {})
    return diagnosticsQueue
  })

  core.register('ai:save-style-template', async (params) => {
    const values = Array.isArray(params) ? params : [params]
    const name = safeTemplateName(values[0])
    const data = values[1]
    const text = messages()
    if (!name) return { ok: false, error: text.templateNameInvalid }
    try {
      await mkdir(directory, { recursive: true })
      const body = data && typeof data === 'object' ? { ...data, name } : { name }
      await atomicWriteFile(join(directory, `${name}.json`), Buffer.from(JSON.stringify(body, null, 2)))
      return { ok: true }
    } catch (error) {
      return { ok: false, error: error instanceof Error ? error.message : String(error) }
    }
  })

  core.register('ai:list-style-templates', async () => {
    try {
      const files = (await readdir(directory)).filter((file) => file.endsWith('.json'))
      const rows = await Promise.all(
        files.map(async (file) => {
          try {
            const raw = JSON.parse(await readFile(join(directory, file), 'utf8')) as Record<
              string,
              unknown
            >
            return {
              name: typeof raw.name === 'string' ? raw.name : file.replace(/\.json$/, ''),
              topic: typeof raw.topic === 'string' ? raw.topic : '',
              createdAt: typeof raw.createdAt === 'string' ? raw.createdAt : '',
            }
          } catch {
            return null
          }
        }),
      )
      return rows.filter((row): row is NonNullable<typeof row> => row !== null)
    } catch {
      return []
    }
  })

  core.register('ai:load-style-template', async (params) => {
    const name = safeTemplateName(params)
    const text = messages()
    if (!name) return { ok: false, error: text.templateNameInvalid }
    try {
      const raw = JSON.parse(await readFile(join(directory, `${name}.json`), 'utf8')) as Record<
        string,
        unknown
      >
      if (typeof raw.styleSkill !== 'string' || !raw.styleSkill) {
        return { ok: false, error: text.templateNoSkill(name) }
      }
      return {
        ok: true,
        styleSkill: raw.styleSkill,
        topic: typeof raw.topic === 'string' ? raw.topic : '',
        ...(raw.layout !== undefined && raw.layout !== null ? { layout: raw.layout } : {}),
      }
    } catch (error) {
      if ((error as NodeJS.ErrnoException).code === 'ENOENT') {
        return { ok: false, error: text.templateMissing(name) }
      }
      return { ok: false, error: error instanceof Error ? error.message : String(error) }
    }
  })
}
