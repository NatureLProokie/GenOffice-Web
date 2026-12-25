// Test the production image against a disposable PostgreSQL volume and browser profiles.
import assert from 'node:assert/strict'
import { execFileSync } from 'node:child_process'
import { randomUUID } from 'node:crypto'
import { existsSync } from 'node:fs'
import { join } from 'node:path'
import { chromium } from 'playwright-core'
import { checkWebPages } from './smoke-web-pages.mjs'
import { checkWebConversion } from './check-web-conversion.mjs'

const project = 'office-test-' + randomUUID().slice(0, 12)
const port = process.env.GENOFFICE_TEST_PORT ?? '18961'
const origin = 'http://127.0.0.1:' + port
function compose(...args) {
  return execFileSync(
    'docker',
    ['compose', '-p', project, '-f', 'packaging/docker/compose.accounts.yaml', ...args],
    {
      env: {
        ...process.env,
        GENOFFICE_PORT: port,
        ...(process.argv[2] ? { GENOFFICE_ACCOUNT_IMAGE: process.argv[2] } : {}),
      },
      encoding: 'utf8',
      timeout: 120000,
    },
  )
}
const mock = () => {
  require('node:http')
    .createServer(async (req, res) => {
      let body = ''
      for await (const part of req) body += part
      if (
        req.headers.authorization !== 'Bearer fixture-private' ||
        req.url !== '/v1/chat/completions' ||
        JSON.parse(body).model !== 'fixture-chat'
      ) {
        res.writeHead(400)
        res.end()
        return
      }
      if (JSON.parse(body).stream) {
        res.writeHead(200, { 'Content-Type': 'text/event-stream' })
        const text = JSON.stringify({
          choices: [
            {
              index: 0,
              delta: { role: 'assistant', content: 'Weekly notes' },
              finish_reason: null,
            },
          ],
        })
        const end = JSON.stringify({ choices: [{ index: 0, delta: {}, finish_reason: 'stop' }] })
        res.end('data: ' + text + '\n\ndata: ' + end + '\n\ndata: [DONE]\n\n')
        return
      }
      res.writeHead(200, { 'Content-Type': 'application/json' })
      res.end(
        JSON.stringify({
          choices: [{ message: { role: 'assistant', content: 'OK' }, finish_reason: 'stop' }],
        }),
      )
    })
    .listen(19093, '127.0.0.1')
}
const password = randomUUID()
const memberEmail = 'member@example.test'
const adminEmail = 'admin@example.test'
async function submitPassword(page, action, endpoint, secret) {
  const submit = page.getByRole('button', { name: action, exact: true })
  const form = page.locator('form').filter({ has: submit })
  const confirm = form.locator('input[name=confirmPassword]')
  const isSubmit = (req) =>
    req.method() === 'POST' && req.url() === origin + '/__account/' + endpoint
  let posts = 0
  const count = (req) => {
    if (isSubmit(req)) posts++
  }
  page.on('request', count)
  try {
    if (endpoint === 'login') {
      assert.equal(await confirm.count(), 0)
    } else {
      await submit.click()
      assert(await confirm.evaluate((el) => el.validity.valueMissing))
      await confirm.fill(secret + 'x')
      await confirm.press('Enter')
      const mismatch = form.getByRole('alert').filter({ hasText: '两次输入的密码不一致' })
      await mismatch.waitFor()
      assert(await confirm.evaluate((el) => el === document.activeElement))
      assert.equal(posts, 0, endpoint + ': invalid confirmation sent a request')
      await confirm.fill(secret)
      await mismatch.waitFor({ state: 'detached' })
    }
    const [request] = await Promise.all([page.waitForRequest(isSubmit), submit.click()])
    assert.equal(posts, 1)
    assert(!Object.hasOwn(request.postDataJSON(), 'confirmPassword'))
  } finally {
    page.off('request', count)
  }
}
async function auth(page, email, action = '登录', secret = password) {
  await page.goto(origin + '/home/')
  if (action === '注册账号') await page.getByRole('button', { name: '注册新账号' }).click()
  await page.locator('input[name=email]').fill(email)
  await page.locator('input[name=password]').fill(secret)
  const endpoint = action === '创建管理员' ? 'setup' : action === '注册账号' ? 'register' : 'login'
  await submitPassword(page, action, endpoint, secret)
  await page.waitForURL('**/home/')
  await page.locator('.account-btn').waitFor()
  await page.waitForFunction(async () => !!(await window.aiOffice.accountStatus()).workspace)
  const status = await page.evaluate(() => window.aiOffice.accountStatus())
  assert.equal(status.email, email)
  assert.equal(status.workspace.role, email === adminEmail ? 'admin' : 'member')
}
async function api(page, path, data, status = 200) {
  const r = await page.context().request.fetch(origin + '/__account/' + path, {
    method: data ? 'POST' : 'GET',
    headers: { Origin: origin },
    data,
  })
  assert.equal(r.status(), status, path + ' returned ' + r.status())
  return r.json()
}
let browser
try {
  compose('up', '-d', '--wait', '--wait-timeout', '60')
  const executablePath = [
    process.env.CHROME_PATH,
    ...[process.env.PROGRAMFILES, process.env['PROGRAMFILES(X86)']]
      .filter(Boolean)
      .map((root) => join(root, 'Google', 'Chrome', 'Application', 'chrome.exe')),
    chromium.executablePath(),
  ].find((p) => p && existsSync(p))
  browser = await chromium.launch({ executablePath })
  const admin = await (await browser.newContext()).newPage()
  const member = await (await browser.newContext()).newPage()
  for (const page of [admin, member]) {
    page.setDefaultTimeout(15000)
    page.on('response', (r) => {
      if (r.status() >= 500) console.log('HTTP', r.status(), new URL(r.url()).pathname)
    })
    page.on('pageerror', (e) => console.log('Browser error:', e.message.slice(0, 160)))
  }
  assert.equal(
    (await fetch(origin + '/api/rpc', { method: 'POST', headers: { Origin: origin } })).status,
    401,
  )
  await auth(admin, adminEmail, '创建管理员')
  console.log('PostgreSQL: administrator setup and Home WebSocket OK')
  await api(member, 'setup', { email: memberEmail, password }, 403)
  await api(member, 'register', { email: memberEmail, password }, 403)
  await checkWebPages(origin, admin, undefined, true)
  await checkWebConversion(origin, admin.request)
  const file = await admin.evaluate(
    async () =>
      (await window.aiOffice.recents({})).entries.find(
        (entry) => entry.name === '浏览器文件 GenOffice.md',
      )?.path,
  )
  assert(file, 'Uploaded file missing from recent files')
  await admin.locator('.account-btn').click()
  const [manage] = await Promise.all([
    admin.waitForEvent('popup'),
    admin.getByRole('link', { name: '工作区管理' }).click(),
  ])
  await manage.locator('summary', { hasText: '添加成员' }).click()
  await manage.locator('input[name=email]').fill(memberEmail)
  await manage.getByLabel('初始密码').fill(password)
  await submitPassword(manage, '创建成员', 'invite', password)
  await manage.getByText(memberEmail, { exact: true }).waitFor()
  await auth(member, memberEmail)
  await api(member, 'admin', undefined, 403)
  await api(member, 'invite', { email: 'another@example.test', password }, 403)
  const fileURL = origin + '/__files?path=' + encodeURIComponent(file)
  assert.equal((await member.request.get(fileURL)).status(), 404)
  assert.equal((await member.evaluate(() => window.aiOffice.recents({}))).entries.length, 0)
  await member.evaluate(async () => {
    const settings = await window.aiOffice.getAiSettings()
    await window.aiOffice.setAiSettings({ ...settings, maxOutputTokens: 7890 })
  })
  const limit = (page) =>
    page.evaluate(async () => (await window.aiOffice.getAiSettings()).maxOutputTokens)
  assert.equal(await limit(member), 7890)
  assert.notEqual(await limit(admin), 7890)
  console.log('Member creation, roles, recent files, downloads and settings isolation OK')
  const info = await api(admin, 'admin')
  const id = info.members.find((u) => u.email === memberEmail).id
  await api(admin, 'member', { id, enabled: true, dailyLimit: 1 })
  compose('exec', '-T', '-d', '-u', '1000', 'web', 'node', '-e', '(' + mock.toString() + ')()')
  await manage.locator('[name=baseUrl]').fill('http://127.0.0.1:19093/v1')
  await manage.locator('[name=model]').fill('fixture-chat')
  await manage.locator('[name=key]').fill('fixture-private')
  await manage.getByRole('button', { name: '保存模型' }).click()
  await manage.locator('.notice', { hasText: '设置已保存' }).waitFor()
  assert(!JSON.stringify(await api(admin, 'admin')).includes('fixture-private'))
  await member.waitForFunction(
    async () => (await window.aiOffice.getAiSettings()).providers.custom?.model === 'fixture-chat',
  )
  // Opening the management link leaves the account settings dialog open.
  await admin.locator('.set-nav-item[data-section="aiModel"]').click()
  const managed = admin.locator('.set-ai-workspace-model')
  assert.equal(await managed.textContent(), 'fixture-chat')
  assert.equal(await admin.locator('#set-ai-key,#set-ai-base-url').count(), 0)
  const settings = await member.evaluate(() => window.aiOffice.getAiSettings())
  assert.equal(settings.provider, 'custom')
  assert(!JSON.stringify(settings).includes('fixture-private'))
  const chat = () =>
    member.evaluate(async () =>
      window.aiOffice.testAiSettings(await window.aiOffice.getAiSettings()),
    )
  const first = await chat()
  assert(first.ok, first.error)
  const named = await admin.evaluate(() =>
    window.aiNamingApi.suggestFileName({ content: 'Meeting summary for Wednesday' }),
  )
  assert.equal(named.name, 'Weekly notes')
  assert.equal((await api(admin, 'session')).user.requests, 1)
  const reply = await admin.evaluate(async () => {
    const api = window.aiOffice
    const chunks = []
    const requestId = crypto.randomUUID()
    const unsubscribe = api.onAiStream((chunk) => {
      if (chunk.requestId === requestId) chunks.push(chunk)
    })
    try {
      await api.aiStream({
        requestId,
        settings: await api.getAiSettings(),
        system: '',
        messages: [{ role: 'user', text: 'Hello' }],
      })
      return chunks
    } finally {
      unsubscribe()
    }
  })
  assert.equal(reply.at(-1)?.type, 'done')
  assert.equal(
    reply
      .filter((chunk) => chunk.type === 'delta')
      .map((chunk) => chunk.text)
      .join(''),
    'Weekly notes',
  )
  assert.equal((await api(admin, 'session')).user.requests, 2)
  // Saving an unrelated preference while the shared entry is active must
  // not opt the user into a personal endpoint if the admin later removes it.
  await admin.evaluate(async () => {
    const prefs = await window.aiOffice.getAiSettings()
    prefs.customEndpoints.push({
      id: 'private',
      name: 'Personal',
      model: 'mine',
      apiKey: 'personal',
      baseUrl: 'https://individual.invalid/v1',
    })
    await window.aiOffice.setAiSettings(prefs)
  })
  await api(admin, 'policy', { model: '', baseUrl: '', key: '' })
  await managed.waitFor({ state: 'detached' })
  assert.equal((await admin.evaluate(() => window.aiOffice.getAiSettings())).provider, 'genspark')
  await admin.evaluate(async () => {
    const prefs = await window.aiOffice.getAiSettings()
    await window.aiOffice.setAiSettings({ ...prefs, provider: 'custom', customEndpoint: 'private' })
  })
  await api(admin, 'policy', {
    model: 'fixture-chat',
    baseUrl: 'http://127.0.0.1:19093/v1',
    key: 'fixture-private',
  })
  await admin.waitForFunction(
    async () => (await window.aiOffice.getAiSettings()).customEndpoints?.length === 2,
  )
  const personal = await admin.evaluate(() => window.aiOffice.getAiSettings())
  assert.equal(personal.provider, 'custom')
  assert.equal(personal.providers.custom.model, 'mine')
  await admin.locator('.set-dialog .set-close').click()
  assert.equal((await chat()).ok, false)
  assert.equal((await api(member, 'session')).user.requests, 1)
  console.log('Managed model, private key boundary and quota OK')
  const closed = member.waitForURL('**/login')
  await api(admin, 'member', { id, enabled: false, dailyLimit: 1 })
  await closed
  assert.equal((await api(member, 'session')).user, null)
  await api(member, 'login', { email: memberEmail, password }, 401)
  await api(admin, 'member', { id, enabled: true, dailyLimit: null })
  await api(admin, 'policy', { registration: true })
  await auth(member, 'public@example.test', '注册账号')
  assert.equal((await api(member, 'session')).user.role, 'member')
  await Promise.all([member.waitForURL('**/login'), api(member, 'logout', {})])
  await api(admin, 'policy', { registration: false })
  await auth(member, memberEmail)
  const replacement = randomUUID()
  assert.equal(await limit(member), 7890)
  const otherAccount = await member.context().newPage()
  await otherAccount.goto(origin + '/account')
  await otherAccount.getByRole('heading', { name: '我的账号' }).waitFor()
  await member.goto(origin + '/account')
  await member.locator('summary', { hasText: '修改密码' }).click()
  await member.getByLabel('当前密码', { exact: true }).fill(password)
  await member.getByLabel('新密码', { exact: true }).fill(replacement)
  await submitPassword(member, '更改密码并退出所有设备', 'password', replacement)
  await member.waitForURL('**/login')
  await otherAccount.getByRole('heading', { name: '登录', exact: true }).waitFor()
  await otherAccount.close()
  assert.equal((await api(member, 'session')).user, null)
  await api(member, 'login', { email: memberEmail, password }, 401)
  await api(member, 'login', { email: memberEmail, password: replacement })
  await member.close()
  console.log('Session revocation, registration policy, password changes OK')
  await manage.close()
  const reconnected = admin.waitForEvent('load', { timeout: 60000 })
  compose('restart', 'web')
  compose('up', '--wait', '--wait-timeout', '60', '--no-deps', 'web')
  await reconnected
  await admin.locator('.account-btn').waitFor()
  assert.equal((await admin.evaluate(() => window.aiOffice.accountStatus())).email, adminEmail)
  assert.equal((await api(admin, 'session')).user.role, 'admin')
  assert((await (await admin.request.get(fileURL)).text()).includes('Edited in a browser'))
  await api(admin, 'logout', {})
  assert.equal((await admin.request.get(fileURL)).status(), 401)
  console.log('Restart persistence and logout OK')
} catch (err) {
  console.log(
    compose('logs', '--tail', '18', 'web').replace(/(token=|pdfJob=)[^\s]+/gi, '[redacted]'),
  )
  throw err
} finally {
  await browser?.close()
  compose('down', '--volumes', '--timeout', '6')
}
