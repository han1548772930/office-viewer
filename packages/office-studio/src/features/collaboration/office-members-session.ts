import type { DocumentPermissionCollaborator } from '../../api/document-permission'
import type { OfficeServerClient } from './office-server-client'
import { OfficeServerError } from './office-server-protocol'
import type { OfficeExternalAccess, OfficeExternalAccessCreate, OfficeExternalAccessUpdate, OfficeDirectoryMember, OfficeDirectoryQuery } from './office-external-access'

export interface OfficeMembersState {
  members: OfficeDirectoryMember[]; ready: boolean; loading: boolean; error?: string
  access: OfficeExternalAccess[]; hasMoreAccess: boolean; accessLoaded: boolean
}
/** Connection-owned directory. Offline members are independent of presence. */
export class OfficeMembersSession {
  private readonly lifetime = new AbortController()
  private generation = 0
  private accessGeneration = 0
  private loading?: Promise<void>
  private reload = false
  private accessRequested = false
  private state: OfficeMembersState = { members: [], ready: false, loading: false, access: [], hasMoreAccess: false, accessLoaded: false }
  private readonly client: OfficeServerClient
  readonly unitId: string
  private readonly guard: (manage?: boolean) => void
  private readonly publish: (value: OfficeMembersState) => void
  constructor(client: OfficeServerClient, unitId: string,
    guard: (manage?: boolean) => void, publish: (value: OfficeMembersState) => void) {
    this.client = client
    this.unitId = unitId
    this.guard = guard
    this.publish = publish
     this.emit() }
  private current(manage = false): void {
    if (this.lifetime.signal.aborted) throw new OfficeServerError('MEMBERS_CLOSED', '成员目录连接已关闭。')
    this.guard(manage)
  }
  private emit(): void { this.publish({ ...this.state, members: [...this.state.members], access: [...this.state.access] }) }
  collaborators(): DocumentPermissionCollaborator[] {
    this.current()
    if (!this.state.ready) throw new OfficeServerError('DIRECTORY_NOT_READY', this.state.error ?? '成员目录正在加载，请稍后重试。')
    return this.state.members.map(member => ({ id: member.userId, role: member.role, subject: { userID: member.userId, name: member.displayName } }))
  }
  invalidate(): void {
    this.accessGeneration++
    this.generation++; this.state.ready = false; this.state.members = []; this.state.access = []; this.state.accessLoaded = false; this.state.hasMoreAccess = false; this.emit()
    this.reload = true
    if (!this.loading) void this.refresh().catch(() => {})
  }
  async query(input: OfficeDirectoryQuery) {
    this.current(); const generation = this.generation
    const result = await this.client.members(this.unitId, input, { signal: this.lifetime.signal })
    this.current()
    if (generation !== this.generation) throw new OfficeServerError('DIRECTORY_CHANGED', '成员目录已更新，请重新查询。')
    return result
  }
  async refresh(): Promise<void> {
    this.current()
    if (this.loading) return this.loading
    this.reload = false
    const generation = this.generation
    this.state.loading = true; this.state.error = undefined; this.emit()
    const task = (async () => {
      try {
        const members: OfficeDirectoryMember[] = [], cursors = new Set<string>()
        let after: string | undefined
        do {
          const page = await this.query({ kind: 'mention', after })
          members.push(...page.members)
          if (members.length > 10_000 || cursors.size > 1000) throw new OfficeServerError('RESOURCE_LIMIT', '文档成员目录超过预算，请使用分页成员查询。')
          after = page.nextAfter ?? undefined
          if (after && cursors.has(after)) throw new OfficeServerError('PROTOCOL_INVALID', '成员目录游标未前进。')
          if (after) cursors.add(after)
        } while (after)
        this.current()
        if (generation === this.generation) { this.state.members = members; this.state.ready = true }
        if (this.accessRequested && generation === this.generation) {
          let manage = false
          try { this.current(true); manage = true } catch { /* Management can be revoked independently of View. */ }
          if (manage) await this.loadAccess()
        }
      } catch (error) {
        if (generation === this.generation && !this.lifetime.signal.aborted) { this.state.ready = false; this.state.members = []; this.state.error = error instanceof Error ? error.message : '成员目录加载失败。' }
        throw error
      } finally {
        if (!this.lifetime.signal.aborted) { this.state.loading = false; this.emit() }
      }
    })()
    this.loading = task
    const finish = () => { if (this.loading === task) this.loading = undefined; if (this.reload && !this.lifetime.signal.aborted) void this.refresh().catch(() => {}) }
    void task.then(finish, finish)
    return task
  }
  async loadAccess(append = false): Promise<void> {
    this.current(true)
    this.accessRequested = true
    const generation = this.generation, readGeneration = ++this.accessGeneration, previous = this.state.access
    const after = append ? previous.at(-1)?.accessId : undefined
    if (append && !this.state.hasMoreAccess) return
    const page = await this.client.externalAccess(this.unitId, after, { signal: this.lifetime.signal })
    this.current(true)
    if (generation !== this.generation || readGeneration !== this.accessGeneration || append && previous !== this.state.access) return
    this.state.access = append ? [...previous, ...page.access] : page.access
    this.state.hasMoreAccess = page.hasMore; this.state.accessLoaded = true; this.emit()
  }
  async create(input: OfficeExternalAccessCreate): Promise<OfficeExternalAccess> {
    this.current(true)
    const result = await this.client.createExternalAccess(this.unitId, input, { signal: this.lifetime.signal })
    this.current(true); this.invalidate(); return result
  }
  async update(accessId: string, input: OfficeExternalAccessUpdate): Promise<OfficeExternalAccess> {
    this.current(true)
    const result = await this.client.updateExternalAccess(this.unitId, accessId, input, { signal: this.lifetime.signal })
    this.current(true); this.invalidate(); return result
  }
  dispose(): void { this.generation++; this.lifetime.abort(); this.state = { members: [], ready: false, loading: false, access: [], hasMoreAccess: false, accessLoaded: false }; this.emit() }
}
