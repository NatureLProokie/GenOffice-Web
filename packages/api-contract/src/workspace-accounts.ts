/** Reserved picker entry. Only the backend can resolve it to a service URL. */
export const WORKSPACE_MODEL_ID = 'genoffice-workspace'

export interface WorkspaceMember {
  id: number
  email: string
  role: 'admin' | 'member'
  enabled: boolean
  requests: number
  dailyLimit: number | null
}

export interface WorkspaceSession {
  user: WorkspaceMember | null
  setup: boolean
  registration: boolean
  model: string
}

export interface WorkspaceAdmin {
  members: WorkspaceMember[]
  registration: boolean
  baseUrl: string
  model: string
  hasKey: boolean
}
