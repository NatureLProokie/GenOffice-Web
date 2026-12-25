import { fork, type ChildProcess } from 'node:child_process'
import { chownSync, mkdirSync, readFileSync, lstatSync } from 'node:fs'
import { join } from 'node:path'
import { openWorkspaceAccounts } from '@genoffice/backend-core/workspace-accounts'
import { startAccountGateway } from '@genoffice/backend-adapter-web/account-gateway'

// Only this launcher retains permission to set UID. It has no network listener,
// never processes HTTP, and only starts fixed scripts under numeric user IDs.
function supervise() {
  if (process.getuid?.() !== 0) throw new Error('Use the accounts Compose deployment on Linux')
  process.setgroups!([])
  process.umask(0o077)
  const base = '/srv/workspaces'
  const children = new Map<number, ChildProcess>()
  const gateway = fork(__filename, ['gateway'], { uid: 1000, gid: 1000 })
  let stopping = false
  const shutdown = () => {
    stopping = true
    gateway.kill()
    for (const child of children.values()) child.kill()
    setTimeout(() => process.exit(0), 6000).unref()
  }
  process.once('SIGTERM', shutdown)
  process.once('SIGINT', shutdown)
  gateway.once('exit', () => {
    for (const child of children.values()) child.kill()
    if (!stopping) process.exit(1)
  })
  gateway.on(
    'message',
    (msg: {
      type: string
      id: number
      email: string
      role: string
      token: string
      model: string
      aiPort: number
      aiToken: string
    }) => {
      if (stopping) return
      if (msg.type === 'model') {
        for (const child of children.values())
          if (child.connected) child.send({ type: 'workspace:model', model: msg.model })
        return
      }
      const id = msg.id
      if (!Number.isInteger(id) || id < 1 || id > 999999) return
      if (msg.type === 'stop') {
        const child = children.get(id)
        if (!child) {
          if (gateway.connected) gateway.send({ id, port: 0 })
          return
        }
        child.kill()
        const deadline = setTimeout(() => child.kill('SIGKILL'), 6000)
        child.once('exit', () => clearTimeout(deadline))
        return
      }
      if (msg.type !== 'start' || children.has(id)) return
      const uid = 10000 + id
      const home = join(base, String(id))
      mkdirSync(home, { recursive: true, mode: 0o700 })
      if (!lstatSync(home).isDirectory()) throw new Error('Invalid workspace')
      chownSync(home, uid, uid)
      const child = fork(join(__dirname, 'web-server.cjs'), ['--port', '0'], {
        uid,
        gid: uid,
        cwd: home,
        env: {
          PATH: process.env.PATH,
          HOME: home,
          USER: 'office' + id,
          LOGNAME: 'office' + id,
          CHROME_PATH: process.env.CHROME_PATH,
          LANG: 'C.UTF-8',
          GENOFFICE_LANG: process.env.GENOFFICE_LANG,
          GENOFFICE_WEB_PUBLIC_PORT: process.env.GENOFFICE_WEB_PUBLIC_PORT,
          GENOFFICE_WEB_TOKEN: msg.token,
          GENOFFICE_LOCAL_EMAIL: msg.email,
          GENOFFICE_LOCAL_ROLE: msg.role,
          GENOFFICE_AI_PORT: String(msg.aiPort),
          GENOFFICE_AI_TICKET: msg.aiToken,
          GENOFFICE_AI_MODEL: msg.model,
          TMPDIR: join(home, 'tmp'),
        },
      })
      children.set(id, child)
      child.on('message', (reply: { type: string; url: string }) => {
        if (reply.type === 'genoffice:ready' && gateway.connected)
          gateway.send({ id, port: Number(new URL(reply.url).port) })
      })
      child.once('exit', () => {
        children.delete(id)
        if (gateway.connected) gateway.send({ id, port: 0 })
      })
    },
  )
}

async function serve() {
  const db = await openWorkspaceAccounts({
    password: readFileSync('/login/password', 'utf8').trim(),
  })
  await startAccountGateway(db, __dirname)
}
if (process.argv[2] === 'gateway')
  void serve().catch((err) => {
    console.error('[accounts] startup failed', err.code ?? err.name)
    process.exit(1)
  })
else supervise()
