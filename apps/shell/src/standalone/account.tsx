import { useEffect, useId, useRef, useState, type FormEvent, type ReactNode } from 'react'
import { createRoot } from 'react-dom/client'
import type { WorkspaceSession, WorkspaceAdmin, WorkspaceMember } from '@genoffice/api-contract'
import './account.css'

async function call<T>(name: string, body?: object): Promise<T> {
  const response = await fetch(
    '/__account/' + name,
    body
      ? {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify(body),
        }
      : {},
  )
  const data = await response.json()
  if (!response.ok) throw new Error(data.error ?? '操作未完成，请重试。')
  return data as T
}
function fields(event: FormEvent<HTMLFormElement>) {
  event.preventDefault()
  return Object.fromEntries(new FormData(event.currentTarget))
}
function Email() {
  return (
    <label>
      邮箱
      <input
        required
        type="email"
        name="email"
        autoComplete="username"
        placeholder="name@example.com"
        maxLength={254}
      />
    </label>
  )
}
function PasswordForm({
  mode,
  onSubmit,
  children,
}: {
  mode: 'login' | 'create' | 'invite' | 'change'
  onSubmit: (data: object, form: HTMLFormElement) => void
  children: ReactNode
}) {
  const login = mode === 'login'
  const confirmation = useRef<HTMLInputElement>(null)
  const [mismatch, setMismatch] = useState(false)
  const errorId = useId()
  return (
    <form
      onSubmit={(event) => {
        const { confirmPassword, ...data } = fields(event)
        if (!login && data.password !== confirmPassword) {
          setMismatch(true)
          confirmation.current?.focus()
          return
        }
        setMismatch(false)
        onSubmit(data, event.currentTarget)
      }}
    >
      {mode === 'change' ? (
        <label>
          当前密码
          <input
            required
            name="currentPassword"
            type="password"
            autoComplete="current-password"
            maxLength={256}
          />
        </label>
      ) : (
        <Email />
      )}
      <label>
        {mode === 'change' ? '新密码' : mode === 'invite' ? '初始密码' : '密码'}
        <input
          required
          name="password"
          type="password"
          autoComplete={login ? 'current-password' : 'new-password'}
          placeholder={login ? '请输入密码' : '至少 10 个字符'}
          minLength={login ? 1 : 10}
          maxLength={256}
          onInput={() => setMismatch(false)}
        />
      </label>
      {!login && (
        <label>
          {mode === 'change' ? '确认新密码' : '确认密码'}
          <input
            ref={confirmation}
            required
            name="confirmPassword"
            type="password"
            autoComplete="new-password"
            placeholder="请再次输入密码"
            maxLength={256}
            aria-invalid={mismatch}
            aria-describedby={mismatch ? errorId : undefined}
            onInput={() => setMismatch(false)}
          />
          {mismatch && (
            <span id={errorId} role="alert" className="password-error">
              两次输入的密码不一致，请重新输入。
            </span>
          )}
        </label>
      )}
      {children}
    </form>
  )
}
function Member({
  user,
  save,
  busy,
}: {
  user: WorkspaceMember
  save: (data: object) => void
  busy: boolean
}) {
  const admin = user.role === 'admin'
  return (
    <form
      className="member"
      onSubmit={(event) => {
        const data = fields(event)
        save({
          id: user.id,
          enabled: data.enabled === 'on',
          dailyLimit: data.limit === '' ? null : Number(data.limit),
        })
      }}
    >
      <div className="identity">
        <strong>{user.email}</strong>
        <small>
          {admin ? '管理员' : user.enabled ? '成员' : '已停用'} · 今日已调用 {user.requests} 次
        </small>
      </div>
      {!admin && (
        <>
          <label>
            每日上限
            <input
              name="limit"
              type="number"
              min={0}
              max={10000000}
              defaultValue={user.dailyLimit ?? ''}
              placeholder="不限"
            />
          </label>
          <label className="check">
            <input name="enabled" type="checkbox" defaultChecked={user.enabled} />
            启用
          </label>
          <button disabled={busy} className="secondary">
            保存
          </button>
        </>
      )}
    </form>
  )
}
function Account() {
  const [session, setSession] = useState<WorkspaceSession>()
  const [admin, setAdmin] = useState<WorkspaceAdmin>()
  const [register, setRegister] = useState(false)
  const [busy, setBusy] = useState(false)
  const [error, setError] = useState('')
  const [notice, setNotice] = useState('')
  const accountChannel = useRef<BroadcastChannel | null>(null)
  function resetBrowser() {
    localStorage.clear()
    sessionStorage.clear()
    // Sending on the listening channel notifies other tabs without reloading this one mid-redirect.
    accountChannel.current?.postMessage('changed')
  }
  async function run(action: () => Promise<void>) {
    setBusy(true)
    setError('')
    setNotice('')
    try {
      await action()
    } catch (err) {
      setError(err instanceof Error ? err.message : '网络异常，请重试。')
    } finally {
      setBusy(false)
    }
  }
  useEffect(() => {
    void run(async () => {
      const data = await call<WorkspaceSession>('session')
      if (data.user && location.pathname === '/login') {
        location.replace('/home/')
        return
      }
      setSession(data)
      if (data.user?.role === 'admin') setAdmin(await call<WorkspaceAdmin>('admin'))
    })
    const channel = new BroadcastChannel('genoffice:account')
    accountChannel.current = channel
    channel.onmessage = () => location.reload()
    return () => {
      channel.close()
      accountChannel.current = null
    }
  }, [])

  const user = session?.user
  const title = session?.setup ? '创建管理员' : register ? '注册账号' : '登录'
  const message = (
    <div aria-live="polite">
      {error && (
        <p className="error" role="alert">
          {error}
        </p>
      )}
      {notice && <p className="notice">{notice}</p>}
    </div>
  )
  const brand = (
    <div className="brand">
      <span>G</span>GenOffice
    </div>
  )
  if (!session)
    return (
      <main className="auth">
        <section>
          {brand}
          {error ? message : <p>正在连接工作区…</p>}
        </section>
      </main>
    )
  if (!user)
    return (
      <main className="auth">
        <section>
          {brand}
          <h1>{title}</h1>
          <p>
            {session.setup
              ? '首次使用，请设置本工作区的管理员邮箱和密码。'
              : register
                ? '使用邮箱创建个人工作区。'
                : '使用本地账号进入个人工作区。'}
          </p>
          <PasswordForm
            key={title}
            mode={session.setup || register ? 'create' : 'login'}
            onSubmit={(body) => {
              void run(async () => {
                await call(session.setup ? 'setup' : register ? 'register' : 'login', body)
                resetBrowser()
                location.replace('/home/')
              })
            }}
          >
            {message}
            <button disabled={busy}>{busy ? '请稍候…' : title}</button>
          </PasswordForm>
          {!session.setup && session.registration && (
            <button
              type="button"
              className="link"
              onClick={() => {
                setError('')
                setRegister(!register)
              }}
            >
              {register ? '已有账号，返回登录' : '注册新账号'}
            </button>
          )}
        </section>
      </main>
    )
  const update = (name: string, data: object, form?: HTMLFormElement) =>
    void run(async () => {
      const saved = await call<WorkspaceAdmin>(name, data)
      setAdmin(saved)
      form?.reset()
      setNotice(name === 'invite' ? '成员已创建。' : '设置已保存。')
    })

  const signOut = (name: string, body: object) =>
    void run(async () => {
      await call(name, body)
      resetBrowser()
      location.replace('/login')
    })
  return (
    <main className="profile">
      <header>
        {brand}
        <a href="/home/">返回首页</a>
      </header>
      <h1>{admin ? '工作区管理' : '我的账号'}</h1>
      <div className="feedback">{message}</div>
      <section>
        <div className="row">
          <div className="identity">
            <strong>{user.email}</strong>
            <small>
              {admin ? '管理员' : '成员'} · 共享模型：{(admin?.model ?? session.model) || '未配置'}{' '}
              · 今日 {user.requests} / {user.dailyLimit ?? '不限'}
            </small>
          </div>
          <button className="secondary" disabled={busy} onClick={() => signOut('logout', {})}>
            退出登录
          </button>
        </div>
        <details>
          <summary>修改密码</summary>
          <PasswordForm mode="change" onSubmit={(data) => signOut('password', data)}>
            <button disabled={busy}>更改密码并退出所有设备</button>
          </PasswordForm>
        </details>
      </section>
      {admin && (
        <>
          <section>
            <h2>共享 AI 模型</h2>
            <p>
              支持 OpenAI
              兼容的聊天服务。配置后，未选择个人服务商的成员默认使用此模型。留空地址和模型可停用。
            </p>
            <form
              key={admin.baseUrl + admin.model + String(admin.hasKey)}
              onSubmit={(e) => {
                const body = fields(e)
                update('policy', { ...body, clearKey: body.clearKey === 'on' }, e.currentTarget)
              }}
            >
              <label>
                服务地址
                <input
                  name="baseUrl"
                  type="url"
                  placeholder="https://api.example.com/v1"
                  defaultValue={admin.baseUrl}
                />
              </label>
              <label>
                模型名称
                <input name="model" defaultValue={admin.model} placeholder="服务端提供的模型 ID" />
              </label>
              <label>
                API 密钥
                <input
                  name="key"
                  type="password"
                  autoComplete="new-password"
                  placeholder={
                    admin.hasKey ? '已保存 · 更换服务地址时请重新填写' : '可选，仅保存在服务器'
                  }
                />
              </label>
              {admin.hasKey && (
                <label className="check">
                  <input type="checkbox" name="clearKey" />
                  移除现有密钥
                </label>
              )}
              <button disabled={busy}>保存模型</button>
            </form>
          </section>
          <section>
            <div className="row">
              <h2>成员管理</h2>
              <label className="check">
                <input
                  disabled={busy}
                  type="checkbox"
                  checked={admin.registration}
                  onChange={(e) => update('policy', { registration: e.target.checked })}
                />
                开放注册
              </label>
            </div>
            <p>
              每日上限按共享模型请求次数计算，留空不限，设为 0
              禁用。停用账号会立即断开连接，个人文件保留。
            </p>
            {admin.members.map((u) => (
              <Member
                key={u.id + ':' + u.enabled + ':' + u.dailyLimit}
                user={u}
                busy={busy}
                save={(body) => update('member', body)}
              />
            ))}
            <details>
              <summary>添加成员</summary>
              <PasswordForm mode="invite" onSubmit={(data, form) => update('invite', data, form)}>
                <button disabled={busy}>创建成员</button>
              </PasswordForm>
            </details>
          </section>
        </>
      )}
    </main>
  )
}
createRoot(document.getElementById('root')!).render(<Account />)
