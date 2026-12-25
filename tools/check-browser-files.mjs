import { strict as assert } from 'node:assert'
import { readFile } from 'node:fs/promises'

export async function checkHomeBar(home) {
  const app = home.locator('.tab-app-menu-btn')
  const add = home.locator('.tab-new-btn')
  const overflow = home.locator('.tab-overflow-btn')
  const menu = home.locator('.web-tab-menu')
  const action = (id) => menu.locator('[data-action="' + id + '"]')
  await app.click()
  await action('starred').click()
  const nav = home.locator('.sidebar-nav .nav-item')
  assert.equal(await nav.nth(1).getAttribute('aria-current'), 'page')
  await home.locator('.tab-home').click()
  assert.equal(await nav.first().getAttribute('aria-current'), 'page')
  await app.click()
  await action('settings').click()
  await home.locator('.set-dialog .set-close').click()
  await add.click()
  assert.equal(await menu.getByRole('menuitem').count(), 8)
  await home.keyboard.press('ArrowDown')
  assert.equal(await menu.locator(':focus').getAttribute('data-action'), 'xlsx')
  await home.keyboard.press('Escape')
  assert.equal(await menu.count(), 0)
  assert.equal(await add.evaluate((btn) => btn === document.activeElement), true)
  await add.click()
  await action('open').click()
  await home.locator('#genoffice-web-dialog [data-role="cancel"]').click()
  await add.click()
  const [editor] = await Promise.all([home.waitForEvent('popup'), action('md').click()])
  await editor.waitForURL('**/markdown/**')
  await editor.locator('.ProseMirror').first().waitFor()
  await home.bringToFront()
  await overflow.click()
  await action('home').waitFor()
  assert.equal(await menu.getByRole('menuitem').count(), 2)
  const tab = menu.locator('[data-action^="web-"]')
  await tab.click()
  await editor.waitForFunction(() => document.hasFocus(), undefined, { timeout: 5000 })
  await editor.close()
  await home.bringToFront()
  await overflow.click()
  await action('home').waitFor()
  assert.equal(await menu.getByRole('menuitem').count(), 1)
  await overflow.click()
  assert.equal(await menu.count(), 0)
  console.log('[web] Home menu, new file, navigation and browser tab switching passed')
}

export async function checkBrowserFiles(home) {
  home.setDefaultTimeout(15000)
  assert.equal(await home.locator('script[data-workspace]').count(), 1)
  const skip = home.locator('.onb-skip')
  if (
    await skip.waitFor({ timeout: 2500 }).then(
      () => true,
      () => false,
    )
  )
    await skip.click()
  await checkHomeBar(home)
  const choose = home.locator('.quick-card:has(.quick-folder)')
  const dialog = home.locator('#genoffice-web-dialog')
  const name = '浏览器文件 GenOffice.md'
  const original = 'Browser upload marker'
  const edited = 'Edited in a browser'
  async function upload() {
    await choose.click()
    const [chooser] = await Promise.all([
      home.waitForEvent('filechooser'),
      dialog.locator('[data-role="upload"]').click(),
    ])
    const [editor] = await Promise.all([
      home.waitForEvent('popup'),
      chooser.setFiles({ name, mimeType: 'text/markdown', buffer: Buffer.from(original) }),
    ])
    await editor.waitForURL('**/markdown/**')
    await editor.locator('.ProseMirror').filter({ hasText: original }).first().waitFor()
    return editor
  }
  const editor = await upload()
  await editor.locator('.ProseMirror').filter({ hasText: original }).first().click()
  await editor.keyboard.press('Control+End')
  await editor.keyboard.type(' ' + edited)
  const waitForCloseGuard = (dirty) =>
    editor.waitForFunction(
      (dirty) => !window.dispatchEvent(new Event('beforeunload', { cancelable: true })) === dirty,
      dirty,
      { timeout: 10000 },
    )
  await waitForCloseGuard(true)
  await editor.keyboard.press('Control+s')
  const path = new URL(editor.url()).searchParams.get('path')
  assert(path?.endsWith(name), 'Browser received an unexpected document path')
  await home.waitForFunction(
    async ({ path, edited }) => {
      const response = await fetch('/__files?path=' + encodeURIComponent(path))
      return response.ok && (await response.text()).includes(edited)
    },
    { path, edited },
    { timeout: 10000 },
  )
  // The file becomes visible before the save response arrives over the socket.
  await waitForCloseGuard(false)
  await editor.close()
  const copy = await upload()
  assert.notEqual(new URL(copy.url()).searchParams.get('path'), path)
  await copy.close()
  await choose.click()
  const [download] = await Promise.all([
    home.waitForEvent('download'),
    dialog.locator('a[download="' + name + '"]').click(),
  ])
  assert.equal(download.suggestedFilename(), name)
  assert((await readFile(await download.path(), 'utf8')).includes(edited))
  await dialog.locator('[data-role="cancel"]').click()
  console.log('[web] Local upload, real Markdown edit + Ctrl+S, duplicate name and download passed')
}
