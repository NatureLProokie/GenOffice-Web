import { mkdtempSync, readFileSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { API_METHODS } from '@genoffice/api-contract'
import { BackendCore } from '../src/core'
import { registerSlidesAiService } from '../src/slides-ai-service'

let directory: string

beforeEach(() => {
  directory = mkdtempSync(join(tmpdir(), 'slides-ai-service-'))
})

afterEach(() => {
  rmSync(directory, { recursive: true, force: true })
})

describe('Slides AI service', () => {
  it('saves, lists, and loads style templates using sanitized names', async () => {
    const core = new BackendCore()
    registerSlidesAiService(core, { userDataDir: directory })
    const template = {
      topic: 'Quarterly results',
      styleSkill: 'Use a calm editorial layout.',
      createdAt: '2026-12-19T10:00:00.000Z',
      layout: { title: 'cover', content: 'two-column' },
    }

    await expect(
      core.invoke(API_METHODS.aiSaveStyleTemplate, ['Quarterly / results', template]),
    ).resolves.toEqual({ ok: true })
    const filePath = join(directory, 'style-templates', 'Quarterly _ results.json')
    expect(JSON.parse(readFileSync(filePath, 'utf8'))).toMatchObject({
      name: 'Quarterly _ results',
      ...template,
    })

    await expect(core.invoke(API_METHODS.aiListStyleTemplates)).resolves.toEqual([
      { name: 'Quarterly _ results', topic: template.topic, createdAt: template.createdAt },
    ])
    await expect(
      core.invoke(API_METHODS.aiLoadStyleTemplate, 'Quarterly / results'),
    ).resolves.toEqual({
      ok: true,
      styleSkill: template.styleSkill,
      topic: template.topic,
      layout: template.layout,
    })
    await expect(core.invoke(API_METHODS.aiLoadStyleTemplate, 'missing')).resolves.toMatchObject({
      ok: false,
      error: 'Style template not found: missing',
    })
  })
})
