import { createHash, randomBytes, scrypt, timingSafeEqual } from 'node:crypto'
import postgres from 'postgres'
import type { WorkspaceMember, WorkspaceSession, WorkspaceAdmin } from '@genoffice/api-contract'

export class AccountError extends Error {
  constructor(
    readonly status: number,
    message: string,
  ) {
    super(message)
  }
}

export function sessionHash(token: string): string {
  return createHash('sha256').update(token).digest('hex')
}

function passwordHash(password: string, salt: Buffer): Promise<Buffer> {
  return new Promise((resolve, reject) => {
    scrypt(password, salt, 64, { N: 32768, r: 8, p: 3, maxmem: 64 * 1024 * 1024 }, (err, hash) => {
      if (err) reject(err)
      else resolve(hash)
    })
  })
}

function validatePassword(password: unknown): asserts password is string {
  if (
    typeof password !== 'string' ||
    password.length < 10 ||
    password.length > 256 ||
    !password.trim()
  )
    throw new AccountError(400, '请使用 10 至 256 个字符的密码。')
}

function emailAddress(input: unknown): string {
  const value = typeof input === 'string' ? input.trim().toLowerCase() : ''
  if (value.length > 254 || !/^[^@\s]+@[^@\s]+\.[^@\s]+$/u.test(value))
    throw new AccountError(400, '请输入有效的邮箱地址。')
  return value
}

export const sessionSeconds = 7 * 24 * 60 * 60
export type Form = Record<string, unknown>

export async function openWorkspaceAccounts(options: postgres.Options<{}>) {
  const sql = postgres({ max: 8, connect_timeout: 5, onnotice: () => {}, ...options })
  await sql.begin(async (tx) => {
    await tx`select pg_advisory_xact_lock(715977374)`
    await tx`create table if not exists office_users (
      id integer generated always as identity primary key check (id between 1 and 999999),
      email text unique not null, salt bytea not null, password_scrypt_v1 bytea not null,
      role text not null check (role in ('member','admin')),
      enabled boolean not null default true, daily_limit integer check (daily_limit >= 0),
      usage_day date not null default current_date, requests integer not null default 0,
      created_at timestamptz not null default now())`
    await tx`create table if not exists office_sessions (
      digest text primary key, user_id integer not null references office_users on delete cascade,
      expires_at timestamptz not null)`
    await tx`create index if not exists office_sessions_owner on office_sessions(user_id)`
    await tx`create table if not exists office_policy (
      singleton boolean primary key default true check (singleton), registration boolean not null default false,
      base_url text not null default '', model text not null default '', api_key text not null default '')`
    await tx`insert into office_policy (singleton) values(true) on conflict do nothing`
  })

  const memberFields = sql`id, email, role, enabled, daily_limit as "dailyLimit",
    case when usage_day = current_date then requests else 0 end as requests`
  const invalidLogin = () => new AccountError(401, '邮箱或密码不正确，或账号已停用。')
  async function authenticate(input: Form) {
    const email = emailAddress(input.email)
    const password = input.password
    if (typeof password !== 'string' || password.length > 256) throw invalidLogin()
    const [row] =
      await sql`select id, salt, password_scrypt_v1, enabled from office_users where email = ${email}`
    const hash = await passwordHash(password, row?.salt ?? randomBytes(16))
    if (!row || !timingSafeEqual(hash, row.password_scrypt_v1) || !row.enabled) throw invalidLogin()
    return row.id as number
  }

  async function create(input: Form, mode: 'setup' | 'register' | 'invite') {
    const email = emailAddress(input.email)
    validatePassword(input.password)
    const salt = randomBytes(16)
    const hash = await passwordHash(input.password, salt)
    return sql.begin(async (tx) => {
      const [policy] = await tx`select registration from office_policy for update`
      const [existing] = await tx`select id from office_users limit 1`
      if (mode === 'setup' ? existing : !existing || (mode === 'register' && !policy.registration))
        throw new AccountError(403, '暂时不能注册，请联系管理员或刷新页面。')
      const [row] = await tx`insert into office_users (email, salt, password_scrypt_v1, role)
        values (${email}, ${salt}, ${hash}, ${mode === 'setup' ? 'admin' : 'member'})
        on conflict (email) do nothing returning id`
      if (!row) throw new AccountError(409, '这个邮箱已经注册。')
      return row.id as number
    })
  }

  async function session(id: number, oldDigest: string) {
    const token = randomBytes(32).toString('hex')
    await sql.begin(async (tx) => {
      await tx`delete from office_sessions where expires_at <= now() or digest = ${oldDigest}`
      const [row] = await tx`insert into office_sessions (digest, user_id, expires_at)
        select ${sessionHash(token)}, id, now() + ${sessionSeconds} * interval '1 second'
        from office_users where id = ${id} and enabled returning user_id`
      if (!row) throw invalidLogin()
    })
    return token
  }

  async function identify(digest: string) {
    if (!digest) return null
    const [user] = await sql<WorkspaceMember[]>`select ${memberFields} from office_users u
      join office_sessions s on u.id=s.user_id where s.digest=${digest} and s.expires_at>now() and u.enabled`
    return user ?? null
  }

  async function status(user: WorkspaceMember | null): Promise<WorkspaceSession> {
    const [state] = await sql`select not exists(select 1 from office_users) as setup,
        registration, model from office_policy`
    return {
      user,
      setup: state.setup,
      registration: state.registration,
      model: user ? state.model : '',
    }
  }

  async function admin(): Promise<WorkspaceAdmin> {
    const [policy] =
      await sql`select registration, model, base_url, api_key <> '' as has_key from office_policy`
    const members = await sql<
      WorkspaceMember[]
    >`select ${memberFields} from office_users order by id`
    return {
      members,
      registration: policy.registration,
      baseUrl: policy.base_url,
      model: policy.model,
      hasKey: policy.has_key,
    }
  }

  async function editMember(input: Form) {
    const { id, enabled, dailyLimit } = input
    if (
      typeof id !== 'number' ||
      !Number.isSafeInteger(id) ||
      typeof enabled !== 'boolean' ||
      (dailyLimit !== null &&
        (typeof dailyLimit !== 'number' ||
          !Number.isInteger(dailyLimit) ||
          dailyLimit < 0 ||
          dailyLimit > 10000000))
    )
      throw new AccountError(400, '请检查账号和每日额度。')
    await sql.begin(async (tx) => {
      const [user] =
        await tx`update office_users set enabled=${enabled}, daily_limit=${dailyLimit} where id=${id} and role='member' returning id`
      if (!user) throw new AccountError(400, '只能修改普通成员。')
      if (!enabled) await tx`delete from office_sessions where user_id=${id}`
    })
    return id
  }

  async function changePassword(user: WorkspaceMember, input: Form) {
    await authenticate({ email: user.email, password: input.currentPassword })
    validatePassword(input.password)
    const salt = randomBytes(16)
    const hash = await passwordHash(input.password, salt)
    await sql.begin(async (tx) => {
      await tx`update office_users set salt=${salt}, password_scrypt_v1=${hash} where id=${user.id}`
      await tx`delete from office_sessions where user_id=${user.id}`
    })
  }

  async function policy(input: Form) {
    if (typeof input.registration === 'boolean') {
      const registration = input.registration
      await sql`update office_policy set registration=${registration}`
      return
    }
    if (
      typeof input.baseUrl !== 'string' ||
      typeof input.model !== 'string' ||
      typeof input.key !== 'string'
    )
      throw new AccountError(400, '请检查模型设置。')
    const base = input.baseUrl.trim().replace(/\/+$/, '')
    const model = input.model.trim()
    const key = input.key.trim()
    const url = URL.canParse(base) ? new URL(base) : null
    if (
      (base || model) &&
      (!url ||
        !['http:', 'https:'].includes(url.protocol) ||
        url.username ||
        url.password ||
        url.hash ||
        url.search ||
        !model ||
        model.length > 200 ||
        base.length > 2000 ||
        /[\r\n]/.test(key))
    )
      throw new AccountError(400, '请填写有效的服务地址和模型名称。')
    // Never forward a previously stored secret to a changed endpoint.
    await sql`update office_policy set model=${model}, base_url=${base},
      api_key=case when ${!base || input.clearKey === true} then '' when ${key} <> '' or base_url <> ${base} then ${key} else api_key end`
  }

  async function reserveRequest(id: number) {
    const [config] = await sql`select base_url, model, api_key from office_policy where model <> ''`
    if (!config) throw new AccountError(409, '管理员尚未设置共享 AI 模型。')
    const [row] = await sql`update office_users set usage_day=current_date,
      requests=case when usage_day=current_date then requests+1 else 1 end
      where id=${id} and enabled and (daily_limit is null or daily_limit >
        case when usage_day=current_date then requests else 0 end) returning id`
    if (!row) throw new AccountError(429, '共享模型的每日调用次数已用完，或账号已停用。')
    return {
      base: config.base_url as string,
      model: config.model as string,
      key: config.api_key as string,
    }
  }

  return {
    create,
    authenticate,
    session,
    identify,
    status,
    admin,
    editMember,
    changePassword,
    policy,
    reserveRequest,
    logout: async (digest: string) => {
      await sql`delete from office_sessions where digest=${digest}`
    },
    close: () => sql.end({ timeout: 3 }),
  }
}
export type WorkspaceAccounts = Awaited<ReturnType<typeof openWorkspaceAccounts>>
