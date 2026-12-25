import { describe, expect, it, vi } from 'vitest'

vi.mock('electron', () => ({ session: { defaultSession: {} } }))

import {
  registerWebTab,
  unregisterWebTab,
  WebTabContents,
} from '../src/web/web-contents'

describe('web tab contents', () => {
  it('emits destroyed exactly once and runs cleanups', () => {
    const tab = new WebTabContents('/docs/?path=/x.docx')
    const calls: string[] = []
    tab.on('destroyed', () => calls.push('a'))
    tab.once('destroyed', () => calls.push('b'))
    tab.destroy()
    tab.destroy()
    expect(calls).toEqual(['a', 'b'])
  })

  it('pushes through deliver and reports its URL', () => {
    const tab = new WebTabContents('/docs/?path=/x.docx')
    const pushed: unknown[] = []
    tab.deliver = (channel, args) => pushed.push([channel, args])
    tab.send('docs:opened', { ok: true })
    expect(pushed).toEqual([['docs:opened', [{ ok: true }]]])
    expect(tab.getURL()).toBe('/docs/?path=/x.docx')
    expect(tab.isDestroyed()).toBe(false)
  })

  it('refuses native printing loudly', () => {
    const tab = new WebTabContents('/docs/')
    expect(() => tab.print()).toThrow(/browser print dialog/)
  })

  it('registers and unregisters cleanly', () => {
    const tab = new WebTabContents('/docs/')
    registerWebTab(tab)
    unregisterWebTab(tab)
  })
})
