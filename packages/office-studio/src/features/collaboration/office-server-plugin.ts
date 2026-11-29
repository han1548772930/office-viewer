import type { OfficeStudio } from '../../api/office-studio'
import type { Disposable } from '../../api/events'
import { OfficeServerClient, type OfficeServerClientOptions } from './office-server-client'
import { IndexedDbSyncJournal, type SyncJournal } from './sync-journal'
import { SyncUnitSession, type SyncConnectionState } from './sync-unit-session'
import { OfficeServerError, syncRecord, type OfficeServerPolicy, type SyncValue, type SyncSnapshot } from './office-server-protocol'
import { canonicalSyncContent } from './sync-content-model'
import { applySyncMutations, mergeSyncHistory } from './sync-mutations'
import { useOfficeServerStore } from './office-server-store'
import { assertSyncPolicyAction, assertSyncPolicyChange } from './sync-permissions'
import { appendHistoryVersionPage, refreshHistoryVersionList } from '../history/history-version-pages'

export interface OfficeServerPluginOptions extends OfficeServerClientOptions {
  journal?: SyncJournal
  databaseName?: string
  onState?: (state: SyncConnectionState) => void
  onEvents?: (unitId: string, events: readonly SyncValue[]) => void
  onPolicy?: (policy: OfficeServerPolicy) => void
}
export interface OfficeServerConnectOptions {
  create?: boolean
  /** Explicitly preserve the open local author as new pending edits. */
  keepLocal?: boolean
  /** Explicitly retire pre-connection snapshot undo callbacks; dirty content is
   * retained in the durable queue before this happens. */
  resetLocalHistory?: boolean
}
interface UnitBinding { session: SyncUnitSession; policy: OfficeServerPolicy; release(): void }
const runtimeOwners = new WeakMap<OfficeStudio, Map<string, OfficeServerPlugin>>()
/** Optional frontend adapter. The native Rust HTTP service has its own process
 * and can also be used through OfficeServerClient without a workbench. */
export class OfficeServerPlugin implements Disposable {
  readonly client: OfficeServerClient
  readonly state: ReturnType<typeof useOfficeServerStore>
  private readonly journal: SyncJournal
  private readonly ownsJournal: boolean
  private readonly units = new Map<string, UnitBinding>()
  private readonly sessionOwners = new Set<SyncUnitSession>()
  private readonly subscriptions: Disposable[] = []
  private readonly connecting = new Set<string>()
  private readonly bound = new Set<string>()
  private disposed = false
  private readonly refreshGenerations = new Map<string, number>()
  private readonly historyLoads = new Map<string, Promise<void>>()
  private identity?: Promise<{ userId: string; displayName: string }>
  constructor(readonly studio: OfficeStudio, private readonly options: OfficeServerPluginOptions) {
    if (studio.isDisposed) throw new Error('工作台已经释放。')
    this.state = useOfficeServerStore(studio.pinia)
    this.client = new OfficeServerClient(options)
    this.ownsJournal = !options.journal
    this.journal = options.journal ?? new IndexedDbSyncJournal(options.databaseName)
    this.subscriptions.push(
      studio.events.addEvent('ContentChanged', event => this.units.get(event.unitId)?.session.observe()),
      studio.events.addEvent('WorkbookDisposed', event => this.disconnect(event.workbookId)),
      studio.events.addEvent('DocDisposed', event => this.disconnect(event.unitId)),
      studio.events.addEvent('LifeCycleChanged', event => { if (event.stage === 'disposed') this.dispose() }),
    )
    const stopHistory = studio.editor.history.onSettled(event => {
      if (event.action !== 'derived' && event.action !== 'clear') this.units.get(event.unitId)?.session.observe()
    }, error => studio.reportObserverError('ContentChanged', error))
    this.subscriptions.push({ dispose: stopHistory })
  }
  private current(): void { if (this.disposed || this.studio.isDisposed) throw new OfficeServerError('DISPOSED', '后端插件已释放。') }
  private notify(callback: () => void): void { try { callback() } catch (error) { this.studio.reportObserverError('ContentChanged', error) } }
  private modelRevision(unitId: string): number {
    return this.studio.getWorkbookModel(unitId) ? this.studio.getWorkbookRevision(unitId) : this.studio.getDocumentRevision(unitId)
  }
  private async authenticate(): Promise<void> {
    this.current()
    try {
      const identity = await (this.identity ??= this.client.identity())
      this.current()
      if (identity.userId !== this.studio.currentUserId) throw new OfficeServerError('AUTH_IDENTITY', '工作台用户与实际后端登录身份不一致。', 403)
    } catch (error) { this.identity = undefined; throw error }
  }
  async connect(unitId: string, options: OfficeServerConnectOptions = {}): Promise<SyncUnitSession> {
    this.current()
    if (this.units.has(unitId) || this.connecting.has(unitId)) throw new OfficeServerError('SYNC_IN_USE', '文档已经连接或正在连接后端。')
    const owner = this.studio.getWorkbookModel(unitId) ?? this.studio.getDocumentModel(unitId)
    if (!owner) throw new Error('请先打开需要同步的文档。')
    const kind = owner.kind, generation = this.studio.editor.history.captureSavepoint(unitId).generation, userId = this.studio.currentUserId
    const assertCurrent = () => {
      this.current()
      const current = kind === 'workbook' ? this.studio.getWorkbookModel(unitId) : this.studio.getDocumentModel(unitId)
      if (!current || current.kind !== kind || this.studio.editor.history.captureSavepoint(unitId).generation !== generation || this.studio.currentUserId !== userId) throw new OfficeServerError('SYNC_OWNER_CHANGED', '文档、用户或内容历史宿主已更换。')
    }
    const oldHistory = this.studio.editor.history.units[unitId]
    if ((oldHistory?.undo.length || oldHistory?.redo.length) && !options.resetLocalHistory) throw new OfficeServerError('SYNC_HISTORY_PRESENT', '该文档含已有本地历史；接入协作需要明确保存编辑并重置旧历史。')
    const owners = runtimeOwners.get(this.studio) ?? new Map<string, OfficeServerPlugin>()
    if (owners.has(unitId)) throw new OfficeServerError('SYNC_IN_USE', '该文档已绑定其他服务连接。')
    owners.set(unitId, this); runtimeOwners.set(this.studio, owners)
    this.connecting.add(unitId)
    const guard = this.studio.registerContentWriteGuard(unitId, () => { throw new OfficeServerError('SYNC_CONNECTING', '正在恢复已确认版本和离线日志。') })
    const releaseHistoryGuard = this.studio.editor.history.registerWriteGuard(unitId, () => { throw new OfficeServerError('SYNC_CONNECTING', '正在连接文档，已有内容和历史暂时保留。') })
    let session: SyncUnitSession | undefined, stopAdapter: (() => void) | undefined
    try {
      let snapshot: SyncSnapshot, policy: OfficeServerPolicy
      try {
        await this.authenticate(); assertCurrent()
        const model = this.studio.getSynchronizedContent(unitId)
        snapshot = options.create ? await this.client.createUnit(model) : await this.client.snapshot(unitId)
        policy = await this.client.permissions(unitId)
      } catch (error) {
        if (!(error instanceof OfficeServerError) || !error.retryable || options.create) throw error
        const cached = await this.journal.read(this.client.baseUrl, this.studio.currentUserId, unitId)
        if (!cached) throw error
        snapshot = cached.confirmed
        // Offline editing uses already cached local content. The service will
        // reauthenticate and recheck current permissions before any submission.
        policy = { protocolVersion: 1, unitId, generation: 0, grants: [], canManage: false,
          ownerUserId: this.studio.currentUserId,
          capabilities: { view: true, edit: true, copy: true, comment: false, export: false, print: false, manage: false, restore: false } }
      }
      assertCurrent()
      if (!policy.capabilities.view) throw new OfficeServerError('PERMISSION_DENIED', '没有查看该文档的权限。', 403)
      snapshot.model = canonicalSyncContent(snapshot.model)
      let authorizationValid = true
      const refreshPolicy = async (): Promise<void> => {
        try {
          await this.authenticate()
          const latest = await this.client.permissions(unitId); assertCurrent()
          policy = latest; authorizationValid = latest.capabilities.view
          const binding = this.units.get(unitId); if (binding) binding.policy = latest
          this.state.setPolicy(latest); this.notify(() => this.options.onPolicy?.(latest))
          if (!latest.capabilities.view) throw new OfficeServerError('PERMISSION_DENIED', '没有查看该文档的权限。', 403)
        } catch (error) {
          if (error instanceof OfficeServerError && (error.status === 401 || error.status === 403)) authorizationValid = false
          throw error
        }
      }
      let publishing = false
      session = new SyncUnitSession({ client: this.client, journal: this.journal, userId: this.studio.currentUserId, unitId,
        host: { read: () => this.studio.getSynchronizedContent(unitId), assertCurrent,
          publish: candidate => {
            assertCurrent(); publishing = true
            try { this.studio.applySynchronizedContent(candidate, { modelRevision: this.modelRevision(unitId), historyGeneration: generation }) }
            finally { publishing = false }
          },
          markSaved: () => { this.studio.editor.markSaved({ kind, ...this.studio.editor.history.captureSavepoint(unitId) }) },
        },
        onState: state => { this.state.setState(state); this.notify(() => this.options.onState?.(state)) }, onEvents: events => this.notify(() => this.options.onEvents?.(unitId, events)),
        beforeSynchronize: async () => {
          await refreshPolicy()
          if (session?.state.pendingCount) assertSyncPolicyChange(policy, userId)
        },
        onPolicyGeneration: async generation => {
          if (generation === policy.generation) return
          await refreshPolicy()
        },
      })
      this.sessionOwners.add(session)
      await session.open(snapshot, options.keepLocal)
      assertCurrent()
      if (options.resetLocalHistory && oldHistory) { oldHistory.undo.splice(0); oldHistory.redo.splice(0) }
      stopAdapter = this.studio.editor.history.bindContentAdapter(unitId, {
        capture: () => this.studio.getSynchronizedContent(unitId),
        validate: (before, after) => {
          assertCurrent(); syncRecord(before); syncRecord(after)
          if (session?.blocked) throw session.state.error ?? new OfficeServerError('SYNC_BLOCKED', '同步当前不可编辑。')
          if (!authorizationValid) throw new OfficeServerError('PERMISSION_DENIED', '后端登录或查看权限已失效。', 403)
          assertSyncPolicyChange(policy, userId, before, after)
        },
        restore: (base, target, revision) => {
          assertCurrent(); syncRecord(base); syncRecord(target)
          const candidate = mergeSyncHistory(base, target, this.studio.getSynchronizedContent(unitId), String(revision))
          this.studio.applySynchronizedContent(candidate, { modelRevision: this.modelRevision(unitId), historyGeneration: generation, localHistory: true })
        },
      })
      guard.dispose()
      releaseHistoryGuard()
      const connected = session, writeGuard = this.studio.registerContentWriteGuard(unitId, candidate => {
        assertCurrent()
        if (!authorizationValid) throw new OfficeServerError('PERMISSION_DENIED', '后端登录或查看权限已失效。', 403)
        assertSyncPolicyChange(policy, userId, candidate ? this.studio.getSynchronizedContent(unitId) : undefined, candidate ? canonicalSyncContent(candidate) : undefined)
        if (!publishing && connected.blocked) throw connected.state.error ?? new OfficeServerError('SYNC_BLOCKED', '同步冲突或日志失败，当前编辑已保留。')
      })
      const outputGuard = this.studio.registerOutputPermissionGuard(unitId, action => {
        assertCurrent()
        if (!authorizationValid || connected.state.error?.status === 401 || connected.state.error?.status === 403) throw new OfficeServerError('PERMISSION_DENIED', '后端登录或查看权限已失效。', 403)
        assertSyncPolicyAction(policy, action)
      })
      this.units.set(unitId, { session, policy, release: () => { writeGuard.dispose(); outputGuard.dispose(); stopAdapter?.() } }); this.bound.add(unitId)
      this.state.setPolicy(policy); this.notify(() => this.options.onPolicy?.(policy))
      return session
    } catch (error) {
      if (session) { const retired = session; retired.dispose(); void retired.drained().then(() => this.sessionOwners.delete(retired)) }
      stopAdapter?.(); throw error
    }
    finally { guard.dispose(); releaseHistoryGuard(); this.connecting.delete(unitId); if (!this.units.has(unitId) && owners.get(unitId) === this) owners.delete(unitId) }
  }
  /** Open a server unit through the ordinary async normalizer, including native
   * Office-source hydration, then attach its confirmed revision. */
  async open(unitId: string, options: OfficeServerConnectOptions = {}): Promise<SyncUnitSession> {
    let snapshot: SyncSnapshot
    try { await this.authenticate(); snapshot = await this.client.snapshot(unitId) }
    catch (error) {
      if (!(error instanceof OfficeServerError) || !error.retryable) throw error
      const cached = await this.journal.read(this.client.baseUrl, this.studio.currentUserId, unitId)
      if (!cached) throw error
      let model = cached.confirmed.model
      for (const item of cached.pending) model = applySyncMutations(model, item.mutations)
      snapshot = { ...cached.confirmed, model }
    }
    this.current()
    if (this.studio.getWorkbookModel(unitId) || this.studio.getDocumentModel(unitId)) return this.connect(unitId, options)
    const model = snapshot.model
    if (model.kind === 'workbook') await this.studio.createWorkbookAsync(model)
    else await this.studio.createDocumentAsync(model)
    return this.connect(unitId, options)
  }
  session(unitId: string): SyncUnitSession | undefined { return this.units.get(unitId)?.session }
  policy(unitId: string): OfficeServerPolicy | undefined { return this.units.get(unitId)?.policy }
  async refresh(unitId: string): Promise<void> {
    this.current()
    const binding = this.units.get(unitId)
    if (!binding) throw new OfficeServerError('SYNC_NOT_READY', '文档未连接后端。')
    const generation = (this.refreshGenerations.get(unitId) ?? 0) + 1
    this.refreshGenerations.set(unitId, generation)
    const [history, jobs, comments] = await Promise.all([this.client.history(unitId), this.client.jobs(unitId), this.client.comments(unitId)])
    this.current()
    if (this.units.get(unitId) !== binding || this.refreshGenerations.get(unitId) !== generation) return
    const merged = refreshHistoryVersionList({ versions: this.state.versions[unitId] ?? [], hasMore: this.state.historyHasMore[unitId] ?? history.hasMore }, history)
    this.state.versions[unitId] = merged.versions; this.state.historyHasMore[unitId] = merged.hasMore
    this.state.jobs[unitId] = jobs; this.state.comments[unitId] = comments
  }
  async loadMoreHistory(unitId: string): Promise<void> {
    this.current()
    const pending = this.historyLoads.get(unitId)
    if (pending) return pending
    const binding = this.units.get(unitId), cursor = this.state.versions[unitId]?.at(-1)?.revision
    if (!binding) throw new OfficeServerError('SYNC_NOT_READY', '文档未连接后端。')
    if (!this.state.historyHasMore[unitId] || cursor === undefined) return
    const task = (async () => {
      this.state.historyLoading[unitId] = true
      try {
        const page = await this.client.history(unitId, cursor)
        this.current()
        if (this.units.get(unitId) !== binding || this.state.versions[unitId]?.at(-1)?.revision !== cursor) return
        const merged = appendHistoryVersionPage({ versions: this.state.versions[unitId] ?? [], hasMore: true }, page, cursor)
        this.state.versions[unitId] = merged.versions; this.state.historyHasMore[unitId] = merged.hasMore
      } finally { if (this.units.get(unitId) === binding) this.state.historyLoading[unitId] = false }
    })()
    this.historyLoads.set(unitId, task)
    try { await task } finally { if (this.historyLoads.get(unitId) === task) this.historyLoads.delete(unitId) }
  }
  async restore(unitId: string, revision: number): Promise<void> {
    this.current()
    const session = this.session(unitId)
    if (!session) throw new OfficeServerError('SYNC_NOT_READY', '文档未连接后端。')
    await session.flush()
    await this.client.restore(unitId, { requestId: crypto.randomUUID(), clientId: 'history-' + crypto.randomUUID(), sourceRevision: revision, baseServerRevision: session.state.serverRevision })
    await session.synchronize(); await this.refresh(unitId)
  }
  async flush(unitId?: string): Promise<void> {
    this.current()
    if (unitId) { const binding = this.units.get(unitId); if (!binding) throw new OfficeServerError('SYNC_NOT_READY', '文档未连接后端。'); await binding.session.flush(); return }
    for (const binding of this.units.values()) await binding.session.flush()
  }
  disconnect(unitId: string): void {
    const binding = this.units.get(unitId); if (!binding) return
    this.units.delete(unitId); binding.session.dispose(); binding.release(); this.bound.delete(unitId); this.state.clear(unitId)
    this.refreshGenerations.delete(unitId); this.historyLoads.delete(unitId)
    void binding.session.drained().then(() => this.sessionOwners.delete(binding.session))
    const owners = runtimeOwners.get(this.studio); if (owners?.get(unitId) === this) owners.delete(unitId)
  }
  dispose(): void {
    if (this.disposed) return
    this.disposed = true
    const sessions = [...this.sessionOwners]
    for (const unitId of [...this.bound]) this.disconnect(unitId)
    for (const subscription of this.subscriptions) subscription.dispose()
    this.subscriptions.splice(0); this.client.dispose()
    if (this.ownsJournal) void Promise.all(sessions.map(session => session.drained())).then(() => this.journal.dispose(), () => this.journal.dispose())
  }
}
