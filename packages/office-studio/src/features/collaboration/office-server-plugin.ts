import { OfficeChatSession } from './office-chat-session.ts'
import { OfficeMembersSession } from './office-members-session'
import { bindDocumentPermissionMembers } from '../../api/document-permission'
import type { OfficeServerIdentity } from './office-external-access'
import { createEmbeddedOfficeStudio, type OfficeStudio } from '../../api/office-studio'
import type { Disposable } from '../../api/events'
import type { DocumentModel, WorkbookModel } from '../../domain/model'
import { shallowRef, watch, type Ref } from 'vue'
import { OfficeServerClient, type OfficeServerClientOptions } from './office-server-client'
import { IndexedDbSyncJournal, type SyncJournal } from './sync-journal'
import { SyncUnitSession, type SyncConnectionState } from './sync-unit-session'
import { OfficeServerError, syncIdentity, syncRecord, type OfficeServerGrant, type OfficeServerPolicy, type SyncRecord, type SyncValue, type SyncSnapshot } from './office-server-protocol'
import { canonicalSyncContent, synchronizedModelInput } from './sync-content-model'
import { withConfirmedSyncPublication } from './sync-confirmed-publication.ts'
import { applySyncMutations, mergeSyncHistory } from './sync-mutations'
import { useOfficeServerStore } from './office-server-store'
import { OfficePresenceSession } from './office-presence-session'
import { decodeOfficePresenceValue, type OfficePresencePosition } from './office-presence-value'
import { OFFICE_EMBEDDED_SHEET_DRAWING, OFFICE_EMBEDDED_SHEET_TAB, readOfficeEmbeddedSheetTab, type OfficeEmbeddedAnchor, type OfficeEmbeddedSheetTarget,
  type OfficeServerEmbedding } from './office-server-embedding'
import { assertSyncPolicyAction, assertSyncPolicyChange } from './sync-permissions'
import { appendHistoryVersionPage, refreshHistoryVersionList } from '../history/history-version-pages'
import { WORKSHEET_LIFECYCLE_COMMANDS } from '../sheet-workbench/sheet-worksheet-lifecycle'
import { SHEET_SHAPE_COMMANDS } from '../../api/sheet-shape-commands'
import { createSheetShape } from '../sheet-shapes/sheet-shape-authoring'
import { sheetClipboardObjectAxes } from '../sheet-workbench/sheet-clipboard-object-geometry'
import type { SheetShapePlacement } from '../../domain/sheet-shapes'
import { collapsedSelection, selectionCollapsed } from '../document/model/document-model'
import { documentPointAtClampedBodyOffset } from '../document/services/document-block-insertion'
import { readOfficeEmbeddedSnapshot, type OfficeEmbeddedSnapshot } from '../../domain/office-embedded-snapshot'
import { historyDefaultWorksheetId } from '../history/office-history-access'

export interface OfficeServerPluginOptions extends OfficeServerClientOptions {
  journal?: SyncJournal
  databaseName?: string
  onState?: (state: SyncConnectionState) => void
  onEvents?: (unitId: string, events: readonly SyncValue[], resyncRequired?: boolean) => void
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
interface UnitBinding {
  session: SyncUnitSession
  policy: OfficeServerPolicy
  presence: OfficePresenceSession
  acceptPolicy(policy: OfficeServerPolicy): void
  release(): void
}
export type OfficeEmbeddedView = Disposable & {
  parentId: string
  embedding: OfficeServerEmbedding
  active: Readonly<Ref<boolean>>
} & ({ mode: 'reference'; studio: OfficeStudio; plugin?: OfficeServerPlugin; kind: 'workbook' | 'document'; save?: () => Promise<void> }
  | { mode: 'snapshot'; model: WorkbookModel | DocumentModel; revision: number })
const runtimeOwners = new WeakMap<OfficeStudio, Map<string, OfficeServerPlugin>>()
function serverEvent(entry: SyncValue): SyncRecord | undefined {
  if (!entry || typeof entry !== 'object' || Array.isArray(entry)) return undefined
  const event = entry.event
  return event && typeof event === 'object' && !Array.isArray(event) ? event : undefined
}
export function officeServerPluginForUnit(studio: OfficeStudio, unitId: string): OfficeServerPlugin | undefined {
  const owner = runtimeOwners.get(studio)?.get(unitId)
  return owner?.session(unitId) ? owner : undefined
}
/** Optional frontend adapter. The native Rust HTTP service has its own process
 * and can also be used through OfficeServerClient without a workbench. */
export class OfficeServerPlugin implements Disposable {
  readonly client: OfficeServerClient
  readonly state: ReturnType<typeof useOfficeServerStore>
  private readonly journal: SyncJournal
  private readonly ownsJournal: boolean
  private readonly units = new Map<string, UnitBinding>()
  private readonly chats = new Map<string, OfficeChatSession>()
  private readonly directories = new Map<string, OfficeMembersSession>()
  private readonly sessionOwners = new Set<SyncUnitSession>()
  private readonly linkedHistory = {
    prepare: (ids: readonly string[], label: string) => SyncUnitSession.prepareLinked(ids.map(id => {
      const session = this.units.get(id)?.session
      if (!session) throw new OfficeServerError('SYNC_LINKED_WAIT', '关联文档必须连接同一服务后共同编辑。')
      return session
    }), label),
  }
  private readonly retiringPresence = new Set<Promise<void>>()
  private readonly embeddedViews = new Set<OfficeEmbeddedView>()
  private readonly subscriptions: Disposable[] = []
  private readonly connecting = new Set<string>()
  private readonly bound = new Set<string>()
  private disposed = false
  private readonly refreshGenerations = new Map<string, number>()
  private readonly historyLoads = new Map<string, Promise<void>>()
  private readonly restoreRequests = new WeakMap<SyncUnitSession, Map<number, Parameters<OfficeServerClient['restore']>[1]>>()
  private identity?: Promise<OfficeServerIdentity>
  readonly studio: OfficeStudio;
  private readonly options: OfficeServerPluginOptions;
  private readonly embeddingAncestors: readonly string[];
  constructor(studio: OfficeStudio, options: OfficeServerPluginOptions,
    embeddingAncestors: readonly string[] = []) {
    this.studio = studio; this.options = options; this.embeddingAncestors = embeddingAncestors;
    
    if (studio.isDisposed) throw new Error('工作台已经释放。')
    this.state = useOfficeServerStore(studio.pinia)
    this.client = new OfficeServerClient(options)
    this.ownsJournal = !options.journal
    this.journal = options.journal ?? new IndexedDbSyncJournal(options.databaseName)
    this.subscriptions.push(
      studio.events.addEvent('ContentChanged', event => this.units.get(event.unitId)?.session.observe()),
      studio.events.addEvent('SelectionsChanged', event => this.updatePresence(event.workbookId)),
      studio.events.addEvent('DocumentInputStateChanged', event => this.updatePresence(event.unitId)),
      studio.events.addEvent('WorkbookDisposed', event => this.disconnect(event.workbookId)),
      studio.events.addEvent('DocDisposed', event => this.disconnect(event.unitId)),
      studio.events.addEvent('LifeCycleChanged', event => { if (event.stage === 'disposed') this.dispose() }),
    )
    const stopHistory = studio.editor.history.onSettled(event => {
      if (event.action !== 'derived' && event.action !== 'clear' && event.action !== 'retire') this.units.get(event.unitId)?.session.observe()
    }, error => studio.reportObserverError('ContentChanged', error))
    this.subscriptions.push({ dispose: stopHistory })
    const stopPresence = watch(() => [studio.editor.state.activeKind, studio.editor.state.workbook.id, studio.editor.state.document.id], () => {
      for (const unitId of this.units.keys()) this.updatePresence(unitId)
    }, { flush: 'post' })
    this.subscriptions.push({ dispose: stopPresence })
  }
  private current(): void { if (this.disposed || this.studio.isDisposed) throw new OfficeServerError('DISPOSED', '后端插件已释放。') }
  private notify(callback: () => void): void { try { callback() } catch (error) { this.studio.reportObserverError('ContentChanged', error) } }
  private modelRevision(unitId: string): number {
    return this.studio.getWorkbookModel(unitId) ? this.studio.getWorkbookRevision(unitId) : this.studio.getDocumentRevision(unitId)
  }
  private updatePresence(unitId: string): void {
    const binding = this.units.get(unitId)
    if (!binding) return
    const { studio } = this
    const state = binding.session.state
    const activeKind = studio.editor.state.activeKind
    const activeId = activeKind === 'workbook' ? studio.activeWorkbookId : studio.activeDocumentId
    if (activeId !== unitId || !binding.policy.capabilities.view || state.status !== 'ready' && state.status !== 'syncing') {
      binding.presence.update()
      return
    }
    let position: OfficePresencePosition | undefined
    if (!state.pendingCount && state.status === 'ready') {
      if (activeKind === 'workbook') {
        const range = studio.getSelection()
        const selectedSheet = studio.getWorkbookModel(unitId)?.sheets.find(sheet => sheet.id === range?.sheetId)
        if (range?.sheetId && range.unitId === unitId && !readOfficeEmbeddedSheetTab(selectedSheet?.metadata)) {
          position = { kind: 'sheet', sheetId: range.sheetId, range: { startRow: range.startRow, endRow: range.endRow,
            startCol: range.startColumn, endCol: range.endColumn } }
        }
      } else {
        const input = studio.getDocumentInputState(unitId)
        if (input?.valid) position = { kind: 'document', location: input.location }
      }
    }
    const value = { version: 1 as const, revision: state.serverRevision }
    binding.presence.update(decodeOfficePresenceValue({ ...value, position }) ?? value)
  }
  private async authenticate(bindInitialIdentity = false): Promise<void> {
    this.current()
    try {
      const identity = await (this.identity ??= this.client.identity())
      this.current()
      const matches = bindInitialIdentity ? this.studio.bindAuthenticatedServerIdentity(identity.userId) : identity.userId === this.studio.currentUserId
      if (!matches) throw new OfficeServerError('AUTH_IDENTITY', '工作台用户与实际后端登录身份不一致。', 403)
    } catch (error) { this.identity = undefined; throw error }
  }
  /** Verifies the bearer and binds a standalone workbench before it opens a document. */
  async signIn(): Promise<void> { await this.authenticate(true) }
  async acceptExternalAccess(displayName: string): Promise<string> {
    this.current()
    if (this.units.size || this.connecting.size) throw new OfficeServerError('SYNC_IN_USE', '请先断开已有连接，再接受外部访问。')
    const access = await this.client.acceptExternalAccess(displayName)
    this.current(); this.identity = undefined; await this.authenticate(true)
    return access.unitId
  }
  async renameExternalIdentity(unitId: string, displayName: string): Promise<void> {
    const binding = this.units.get(unitId), userId = this.studio.currentUserId
    this.members(unitId)
    const identity = await this.client.renameExternalIdentity(displayName)
    this.current()
    if (this.units.get(unitId) !== binding || identity.userId !== userId || this.studio.currentUserId !== userId)
      throw new OfficeServerError('AUTH_CHANGED', '修改名称时文档连接或用户已改变。')
    this.identity = Promise.resolve(identity); this.state.identities[unitId] = identity
    this.directories.get(unitId)?.invalidate(); binding?.presence.refresh()
  }
  private async refreshIdentity(unitId: string): Promise<void> {
    const binding = this.units.get(unitId), userId = this.studio.currentUserId
    if (!binding) return
    const identity = await this.client.identity()
    this.current()
    if (this.units.get(unitId) !== binding || this.studio.currentUserId !== userId || !binding.policy.capabilities.view || this.state.blockedViews[unitId]) return
    if (identity.userId !== userId) throw new OfficeServerError('AUTH_CHANGED', '服务端身份已改变。', 401)
    this.identity = Promise.resolve(identity); this.state.identities[unitId] = identity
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
    let session: SyncUnitSession | undefined, stopAdapter: (() => void) | undefined, accessExpiry: ReturnType<typeof setTimeout> | undefined
    try {
      let snapshot: SyncSnapshot, policy: OfficeServerPolicy
      try {
        await this.authenticate(); assertCurrent()
        const model = this.studio.getSynchronizedContent(unitId)
        snapshot = options.create ? await this.client.createUnit(model) : await this.client.snapshot(unitId)
        policy = await this.client.permissions(unitId)
      } catch (error) {
        if (!(error instanceof OfficeServerError) || !error.retryable || options.create) throw error
        if (userId.startsWith('external-')) throw new OfficeServerError('AUTH_REQUIRED', '外部用户重新打开文档需要在线确认访问权限。', 401)
        const cached = await this.journal.read(this.client.baseUrl, this.studio.currentUserId, unitId)
        if (!cached) throw error
        snapshot = cached.confirmed
        // Offline editing uses already cached local content. The service will
        // reauthenticate and recheck current permissions before any submission.
        policy = { protocolVersion: 1, unitId, generation: 0, grants: [], canManage: false,
          ownerUserId: this.studio.currentUserId,
          capabilities: { view: true, edit: true, copy: true, comment: false, chat: false, export: false, print: false, manage: false, restore: false } }
      }
      assertCurrent()
      if (!policy.capabilities.view) throw new OfficeServerError('PERMISSION_DENIED', '没有查看该文档的权限。', 403)
      assertSyncPolicyAction(policy, 'view')
      snapshot.model = canonicalSyncContent(snapshot.model)
      let authorizationValid = true
      const rejectView = () => {
        clearTimeout(accessExpiry); accessExpiry = undefined
        authorizationValid = false
        this.closeChat(unitId)
        this.closeMembers(unitId)
        if (session && this.units.get(unitId)?.session === session) this.state.blockedViews[unitId] = true
        this.closeEmbeddings(unitId)
        this.studio.notifyContentReadPermissionChanged(unitId)
      }
      const scheduleAccessExpiry = (): void => {
        clearTimeout(accessExpiry); accessExpiry = undefined
        if (policy.validUntil === undefined) return
        const remaining = policy.validUntil - Date.now()
        if (remaining <= 0) { rejectView(); return }
        accessExpiry = setTimeout(scheduleAccessExpiry, Math.min(remaining, 86_400_000))
      }
      const acceptPolicy = (latest: OfficeServerPolicy): void => {
        assertCurrent()
        if (session?.state.status === 'closed') throw new OfficeServerError('SYNC_OWNER_CHANGED', '共享权限的连接已关闭。')
        if (latest.unitId !== unitId) throw new OfficeServerError('PROTOCOL_INVALID', '服务端策略不属于当前文档。')
        if (latest.generation < policy.generation) return
        const membersChanged = latest.generation !== policy.generation
        policy = latest
        authorizationValid = latest.capabilities.view
        if (!authorizationValid || !latest.capabilities.chat) this.closeChat(unitId)
        if (!authorizationValid) this.closeEmbeddings(unitId)
        const binding = this.units.get(unitId)
        if (binding) binding.policy = latest
        this.state.setPolicy(latest)
        if (!authorizationValid) this.closeMembers(unitId)
        else if (membersChanged) this.directories.get(unitId)?.invalidate()
        if (authorizationValid && latest.capabilities.chat && this.units.has(unitId) && !this.chats.has(unitId)) void this.chat(unitId).refresh().catch(() => {})
        this.studio.notifyContentReadPermissionChanged(unitId)
        this.updatePresence(unitId)
        scheduleAccessExpiry()
        this.notify(() => this.options.onPolicy?.(latest))
      }
      const refreshPolicy = async (): Promise<void> => {
        try {
          await this.authenticate()
          acceptPolicy(await this.client.permissions(unitId))
          if (!policy.capabilities.view) throw new OfficeServerError('PERMISSION_DENIED', '没有查看该文档的权限。', 403)
        } catch (error) {
          if (error instanceof OfficeServerError && (error.status === 401 || error.status === 403)) rejectView()
          throw error
        }
      }
      let publishing = false
      session = new SyncUnitSession({ client: this.client, journal: this.journal, userId: this.studio.currentUserId, unitId,
        linkedSession: id => [...this.sessionOwners].find(owner => owner.state.unitId === id && owner.state.status !== 'closed'),
        host: { read: () => this.studio.getSynchronizedContent(unitId), assertCurrent,
          publish: candidate => {
            assertCurrent(); publishing = true
            try { withConfirmedSyncPublication(this.studio, candidate, () => this.studio.applySynchronizedContent(candidate,
              { modelRevision: this.modelRevision(unitId), historyGeneration: generation })) }
            finally { publishing = false }
          },
          markSaved: () => { this.studio.editor.markSaved({ kind, ...this.studio.editor.history.captureSavepoint(unitId) }) },
        },
        onState: state => {
          this.state.setState(state)
          this.updatePresence(unitId)
          this.notify(() => this.options.onState?.(state))
        },
        onEvents: (events, resyncRequired) => {
          const records = events.map(serverEvent)
          if (resyncRequired || records.some(event => event?.type === 'chat')) void this.chats.get(unitId)?.refresh().catch(() => {})
          if (resyncRequired || records.some(event => event?.type === 'members' || event?.type === 'permissions')) this.directories.get(unitId)?.invalidate()
          if (resyncRequired || records.some(event => event?.type === 'members' || event?.type === 'permissions')) void this.refreshIdentity(unitId).catch(() => {})
          if (resyncRequired || records.some(event => event?.type === 'presence' || event?.type === 'permissions' || event?.type === 'revision')) this.units.get(unitId)?.presence.refresh()
          const changed = records.flatMap(event => event?.type === 'embedding' && typeof event.embeddingId === 'string' ? [event.embeddingId] : [])
          if (resyncRequired || changed.length) this.state.markEmbeddingsChanged(unitId, changed, resyncRequired)
          this.notify(() => this.options.onEvents?.(unitId, events, resyncRequired))
        },
        beforeSynchronize: async () => {
          await refreshPolicy()
        },
        validatePending: (before, after) => assertSyncPolicyChange(policy, userId, before, after),
        onPolicyGeneration: async generation => {
          if (generation === policy.generation) return
          await refreshPolicy()
        },
        onViewRejected: rejectView,
      })
      this.sessionOwners.add(session)
      await session.open(snapshot, options.keepLocal)
      assertCurrent()
      if (options.resetLocalHistory && oldHistory) this.studio.editor.history.discardEntries(unitId)
      stopAdapter = this.studio.editor.history.bindContentAdapter(unitId, {
        linked: this.linkedHistory,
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
        prepareRestore: (base, target, revision) => {
          assertCurrent(); syncRecord(base); syncRecord(target)
          if (session?.blocked) throw session.state.error ?? new OfficeServerError('SYNC_BLOCKED', '同步当前不可编辑。')
          if (!authorizationValid) throw new OfficeServerError('PERMISSION_DENIED', '后端登录或查看权限已失效。', 403)
          const current = this.studio.getSynchronizedContent(unitId)
          const candidate = mergeSyncHistory(base, target, current, String(revision))
          assertSyncPolicyChange(policy, userId, current, candidate)
          return this.studio.prepareSynchronizedWorkbookHistory(candidate,
            { modelRevision: this.modelRevision(unitId), historyGeneration: generation })
        },
      })
      guard.dispose()
      releaseHistoryGuard()
      const connected = session, writeGuard = this.studio.registerContentWriteGuard(unitId, (candidate, threadScope) => {
        assertCurrent()
        if (!authorizationValid) throw new OfficeServerError('PERMISSION_DENIED', '后端登录或查看权限已失效。', 403)
        assertSyncPolicyChange(policy, userId, candidate ? this.studio.getSynchronizedContent(unitId) : undefined,
          candidate ? canonicalSyncContent(candidate) : undefined, threadScope)
        if (!publishing && connected.blocked) throw connected.state.error ?? new OfficeServerError('SYNC_BLOCKED', '同步冲突或日志失败，当前编辑已保留。')
      })
      const assertOutput = (action: 'export' | 'print' | 'copy') => {
        assertCurrent()
        if (!authorizationValid || connected.state.error?.status === 401 || connected.state.error?.status === 403) throw new OfficeServerError('PERMISSION_DENIED', '后端登录或查看权限已失效。', 403)
        assertSyncPolicyAction(policy, action)
      }
      const outputGuard = this.studio.registerOutputPermissionGuard(unitId, assertOutput, () => assertOutput('copy'))
      const protectionGuard = this.studio.getWorkbookModel(unitId) ? this.studio.registerProtectionPermissionProvider(unitId, () => {
        let current = authorizationValid && policy.capabilities.view && policy.capabilities.manage && policy.canManage
        try { assertCurrent() } catch { current = false }
        return { createProtect: current, manageProtect: current, generation: policy.generation }
      }) : undefined
      const readGuard = this.studio.registerContentReadGuard(unitId, () => {
        assertCurrent()
        assertSyncPolicyAction(policy, 'view')
        if (!authorizationValid || !policy.capabilities.view) throw new OfficeServerError('PERMISSION_DENIED', '后端登录或查看权限已失效。', 403)
      })
      const presence = new OfficePresenceSession(this.client, unitId, userId, members => {
        if (this.units.get(unitId)?.presence === presence) this.state.presence[unitId] = members
      })
      const memberSource = kind === 'document' ? bindDocumentPermissionMembers(this.studio, unitId, () => this.members(unitId).collaborators()) : undefined
      this.units.set(unitId, { session, policy, presence, acceptPolicy,
        release: () => { clearTimeout(accessExpiry); memberSource?.dispose(); this.closeMembers(unitId); writeGuard.dispose(); outputGuard.dispose(); readGuard.dispose(); protectionGuard?.dispose(); stopAdapter?.() } })
      this.bound.add(unitId)
      for (const owner of this.sessionOwners) owner.resumeLinked()
      this.updatePresence(unitId)
      this.state.setPolicy(policy); this.notify(() => this.options.onPolicy?.(policy))
      scheduleAccessExpiry()
      if (authorizationValid) {
        void this.members(unitId).refresh().catch(() => {})
        if (policy.capabilities.chat) void this.chat(unitId).refresh().catch(() => {})
      }
      void this.identity?.then(identity => { if (this.units.get(unitId)?.session === session && authorizationValid) this.state.identities[unitId] = identity })
      return session
    } catch (error) {
      clearTimeout(accessExpiry)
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
      if (this.studio.currentUserId.startsWith('external-')) throw new OfficeServerError('AUTH_REQUIRED', '外部用户重新打开文档需要在线确认访问权限。', 401)
      const cached = await this.journal.read(this.client.baseUrl, this.studio.currentUserId, unitId)
      if (!cached) throw error
      let model = cached.confirmed.model
      for (const item of cached.pending) model = applySyncMutations(model, item.mutations)
      snapshot = { ...cached.confirmed, model }
    }
    this.current()
    if (this.studio.getWorkbookModel(unitId) || this.studio.getDocumentModel(unitId)) return this.connect(unitId, options)
    const model = synchronizedModelInput(snapshot.model)
    if (model.kind === 'workbook') await this.studio.createWorkbookAsync(model)
    else await this.studio.createDocumentAsync(model)
    return this.connect(unitId, options)
  }
  session(unitId: string): SyncUnitSession | undefined { return this.units.get(unitId)?.session }
  policy(unitId: string): OfficeServerPolicy | undefined { return this.units.get(unitId)?.policy }
  async replacePermissions(unitId: string, generation: number, grants: OfficeServerGrant[]): Promise<void> {
    this.current()
    const binding = this.units.get(unitId)
    if (!binding?.policy.canManage) throw new OfficeServerError('PERMISSION_DENIED', '没有管理该文档共享权限的权限。', 403)
    if (binding.policy.generation !== generation) throw new OfficeServerError('POLICY_CHANGED', '共享权限已经更新，请重新打开规则再保存。', 409)
    const updated = await this.client.setPermissions(unitId, generation, grants)
    this.current()
    if (this.units.get(unitId) === binding) binding.acceptPolicy(updated)
  }
  private embeddingParent(unitId: string, action: 'view' | 'edit' = 'view'): UnitBinding {
    this.current()
    const binding = this.units.get(unitId)
    if (!binding) throw new OfficeServerError('SYNC_NOT_READY', '父文档未连接后端。')
    const error = binding.session.state.error
    if (error?.status === 401 || error?.status === 403) throw error
    assertSyncPolicyAction(binding.policy, action)
    return binding
  }

  async embeddingCatalog(unitId: string, signal?: AbortSignal): Promise<OfficeServerEmbedding[]> {
    const owner = this.embeddingParent(unitId)
    const result = await this.client.embeddingCatalog(unitId, { signal })
    if (this.embeddingParent(unitId) !== owner) throw new OfficeServerError('SYNC_OWNER_CHANGED', '父文档的连接已改变。')
    return result
  }

  async addEmbedding(unitId: string, input: OfficeServerEmbedding): Promise<OfficeServerEmbedding> {
    this.embeddingParent(unitId, 'edit')
    return this.client.setEmbedding(unitId, input)
  }

  async listEmbeddingSheetTargets(unitId: string, embeddingId: string, signal?: AbortSignal): Promise<Array<{ value: string; label: string }>> {
    const parent = this.embeddingParent(unitId)
    const { worksheets } = await this.client.embeddingTargets(unitId, embeddingId, { signal })
    if (this.embeddingParent(unitId) !== parent) throw new OfficeServerError('SYNC_OWNER_CHANGED', '父文档的连接已改变。')
    return worksheets
  }

  private async embeddingAttachment(unitId: string, embeddingId: string, target?: OfficeEmbeddedSheetTarget): Promise<{
    record: OfficeServerEmbedding; displayTarget?: OfficeEmbeddedSheetTarget; snapshot?: OfficeEmbeddedSnapshot
  }> {
    const { embedding: record, worksheets } = await this.client.embeddingTargets(unitId, embeddingId)
    let displayTarget: OfficeEmbeddedSheetTarget | undefined
    if (target) {
      const subUnitId = syncIdentity(target.subUnitId, '嵌入工作表')
      if (!worksheets.some(sheet => sheet.value === subUnitId)) throw new OfficeServerError('EMBED_TARGET_MISSING', '选定的嵌入工作表不存在或不可查看。')
      displayTarget = { subUnitId }
    }
    if (record.mode === 'reference') return { record, displayTarget }
    const pinned = await this.client.embedding(unitId, embeddingId)
    const snapshot = readOfficeEmbeddedSnapshot({ revision: pinned.childRevision, model: pinned.snapshot }, record.childId)
    if (pinned.mode !== 'snapshot' || pinned.childRevision !== record.childRevision || !snapshot) {
      throw new OfficeServerError('EMBED_SOURCE_CHANGED', '嵌入快照的确认版本已改变。')
    }
    return { record, displayTarget, snapshot }
  }

  async attachEmbeddingSheetTab(unitId: string, embeddingId: string, target?: OfficeEmbeddedSheetTarget): Promise<string> {
    const parent = this.embeddingParent(unitId, 'edit')
    const workbook = this.studio.getWorkbookModel(unitId)
    if (!workbook) throw new OfficeServerError('EMBED_HOST_MISMATCH', '工作表标签需要以工作簿为宿主。')
    const expectedRevision = this.studio.getWorkbookRevision(unitId)
    const expectedHistoryGeneration = this.studio.editor.history.captureSavepoint(unitId).generation
    const { record, displayTarget, snapshot } = await this.embeddingAttachment(unitId, embeddingId, target)
    if (this.embeddingParent(unitId, 'edit') !== parent) throw new OfficeServerError('SYNC_OWNER_CHANGED', '父工作簿的连接已改变。')
    const existing = this.studio.getWorkbookModel(unitId)?.sheets.find(sheet => {
      const tab = readOfficeEmbeddedSheetTab(sheet.metadata)
      return tab?.embeddingId === record.embeddingId && tab.childId === record.childId && tab.displayTarget?.subUnitId === displayTarget?.subUnitId
    })
    if (existing) {
      if (existing.visible === false) this.studio.executeCommandSync(WORKSHEET_LIFECYCLE_COMMANDS.show, { unitId, sheetId: existing.id })
      this.studio.setSelection(unitId, existing.id, { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 })
      return existing.id
    }
    const id = crypto.randomUUID()
    const inserted = this.studio.executeCommandSync(WORKSHEET_LIFECYCLE_COMMANDS.insert, {
      unitId, expectedRevision, expectedHistoryGeneration,
      sheet: { id, name: '嵌入文档', metadata: { [OFFICE_EMBEDDED_SHEET_TAB]: {
        version: 1, embeddingId: record.embeddingId, childId: record.childId, parentUnitId: unitId,
        ...(displayTarget ? { displayTarget } : {}),
        ...(snapshot ? { snapshot } : {}),
      } } },
    })
    if (!inserted) throw new OfficeServerError('EMBED_HOST_CHANGED', '工作表标签插入已取消。')
    return id
  }

  async removeEmbedding(unitId: string, embeddingId: string): Promise<void> {
    const owner = this.embeddingParent(unitId, 'edit')
    await this.client.removeEmbedding(unitId, embeddingId)
    if (this.units.get(unitId) === owner) this.closeEmbeddings(unitId, embeddingId)
  }

  async attachEmbeddingSheetDrawing(unitId: string, embeddingId: string, placement?: SheetShapePlacement, target?: OfficeEmbeddedSheetTarget): Promise<string> {
    const parent = this.embeddingParent(unitId, 'edit')
    const workbook = this.studio.getWorkbookModel(unitId)
    const selection = this.studio.getSelection()
    const sheet = workbook?.sheets.find(sheet => sheet.id === workbook.activeSheetId)
    if (!workbook || !sheet || readOfficeEmbeddedSheetTab(sheet.metadata)) {
      throw new OfficeServerError('EMBED_HOST_MISMATCH', '请选择可编辑的工作表网格。')
    }
    const sameSelection = selection?.unitId === unitId && selection.sheetId === sheet.id
    const row = sameSelection ? selection.startRow : 0, column = sameSelection ? selection.startColumn : 0
    const expectedRevision = this.studio.getWorkbookRevision(unitId)
    const expectedHistoryGeneration = this.studio.editor.history.captureSavepoint(unitId).generation
    const { record, displayTarget, snapshot } = await this.embeddingAttachment(unitId, embeddingId, target)
    if (this.embeddingParent(unitId, 'edit') !== parent || this.studio.getWorkbookModel(unitId)?.activeSheetId !== sheet.id) {
      throw new OfficeServerError('SYNC_OWNER_CHANGED', '嵌入对象的目标工作表已改变。')
    }
    const axes = sheetClipboardObjectAxes(workbook, sheet)
    const anchor: OfficeEmbeddedAnchor = { version: 1, embeddingId: record.embeddingId, childId: record.childId, parentUnitId: unitId,
      ...(snapshot ? { snapshot } : {}),
      ...(displayTarget ? { displayTarget } : {}) }
    const shape = createSheetShape(sheet.id, {
      preset: 'roundRect', name: '嵌入文档', description: '打开嵌入文档',
      left: axes.columns.offset(column), top: axes.rows.offset(row), width: 320, height: 128,
      placement: placement ?? { kind: 'position', from: { row, column, rowOffset: 0, columnOffset: 0 }, width: 320, height: 128 },
      shapeData: { version: 1, fill: { kind: 'solid', color: '#eaf1fb' }, stroke: { fill: { kind: 'solid', color: '#51709b' }, width: 1 },
        text: { text: '嵌入文档 · ' + anchor.childId, color: '#203354', align: 'center', verticalAlign: 'middle', wrap: true } },
    }, sheet.shapes)
    shape.metadata = { ...shape.metadata, [OFFICE_EMBEDDED_SHEET_DRAWING]: anchor }
    const inserted = this.studio.executeCommandSync(SHEET_SHAPE_COMMANDS.insert, {
      unitId, sheetId: sheet.id, expectedRevision, expectedHistoryGeneration, shapes: [shape],
    })
    if (!inserted) throw new OfficeServerError('EMBED_HOST_CHANGED', '嵌入对象插入已取消。')
    return shape.id
  }

  async attachEmbeddingDocBlock(unitId: string, embeddingId: string, startIndex?: number, target?: OfficeEmbeddedSheetTarget): Promise<string> {
    const parent = this.embeddingParent(unitId, 'edit')
    const document = this.studio.getDocumentModel(unitId)
    if (!document) throw new OfficeServerError('EMBED_HOST_MISMATCH', '嵌入块需要以文档正文为宿主。')
    const input = this.studio.getDocumentInputState(unitId)
    const location = input?.valid && input.location.kind === 'body' && !input.location.host ? input.location : undefined
    const selection = startIndex === undefined && location
      ? collapsedSelection(selectionCollapsed(location.selection) ? location.selection.anchor : location.selection.focus)
      : collapsedSelection(documentPointAtClampedBodyOffset(document, startIndex ?? Number.MAX_SAFE_INTEGER))
    const revision = this.studio.getDocumentRevision(unitId)
    const history = this.studio.editor.history.captureSavepoint(unitId).generation
    const { record, displayTarget, snapshot } = await this.embeddingAttachment(unitId, embeddingId, target)
    if (this.embeddingParent(unitId, 'edit') !== parent || this.studio.getDocumentRevision(unitId) !== revision
      || this.studio.editor.history.captureSavepoint(unitId).generation !== history
      || this.studio.getDocumentInputState(unitId)?.generation !== input?.generation) {
      throw new OfficeServerError('EMBED_HOST_CHANGED', '嵌入块的插入位置已改变。')
    }
    const blockId = crypto.randomUUID()
    const anchor: OfficeEmbeddedAnchor = { version: 1, embeddingId: record.embeddingId, childId: record.childId, parentUnitId: unitId,
      ...(snapshot ? { snapshot } : {}),
      ...(displayTarget ? { displayTarget } : {}) }
    const result = this.studio.executeDocumentEditorCommand(unitId, { id: 'doc.command.insert-embedded-unit', blockId, anchor }, selection)
    if (!result.changed) throw new OfficeServerError('EMBED_HOST_CHANGED', '嵌入块插入已取消。')
    this.studio.setDocumentInputSelection(unitId, result.selection)
    return blockId
  }

  async openEmbedding(unitId: string, embeddingId: string, signal?: AbortSignal, sourceUnitId = unitId,
    displayTarget?: OfficeEmbeddedSheetTarget): Promise<OfficeEmbeddedView> {
    const owner = this.embeddingParent(unitId)
    const source = syncIdentity(sourceUnitId, '嵌入来源宿主')
    const current = () => {
      signal?.throwIfAborted()
      if (this.embeddingParent(unitId) !== owner) throw new OfficeServerError('SYNC_OWNER_CHANGED', '父文档的连接已改变。')
    }
    const embedding = await this.client.embedding(source, embeddingId, { signal })
    current()
    if (embedding.childId === unitId || this.embeddingAncestors.includes(embedding.childId)) {
      throw new OfficeServerError('EMBED_HOST_MISMATCH', '嵌入文档不能再次打开当前文档或其上层宿主。')
    }
    const child = createEmbeddedOfficeStudio(this.studio)
    const applyDisplayTarget = (model?: WorkbookModel) => {
      if (!model?.id) return
      const sheetId = historyDefaultWorksheetId(model, child.currentUserId, displayTarget?.subUnitId)
      if (sheetId) child.setSelection(model.id, sheetId, { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 })
    }
    let plugin: OfficeServerPlugin | undefined
    let view: OfficeEmbeddedView | undefined
    const active = shallowRef(true)
    const release = new AbortController()
    let recheck: ReturnType<typeof setTimeout> | undefined
    const close = () => {
      if (!active.value) return
      active.value = false
      clearTimeout(recheck)
      release.abort()
      if (view) this.embeddedViews.delete(view)
      plugin?.dispose()
      child.dispose()
      signal?.removeEventListener('abort', close)
    }
    // Office reopen assigns a new editor unit ID. The original relationship
    // stays on its service parent and must still authorize the viewer there.
    const revalidateSource = async () => {
      if (!active.value) return
      try {
        const records = await this.client.embeddingCatalog(source, { signal: release.signal })
        current()
        if (!records.some(record => record.embeddingId === embedding.embeddingId && record.childId === embedding.childId
          && record.mode === embedding.mode && record.childRevision === embedding.childRevision)) close()
      } catch (error) {
        if (!(error instanceof OfficeServerError && error.retryable)) close()
      } finally {
        if (active.value) recheck = setTimeout(() => { void revalidateSource() }, 15_000)
      }
    }
    signal?.addEventListener('abort', close, { once: true })
    try {
      if (embedding.mode === 'snapshot') {
        const data = embedding.snapshot, revision = embedding.childRevision
        if (!data || revision === undefined) throw new OfficeServerError('PROTOCOL_INVALID', '嵌入快照缺少已确认版本。')
        let model = data.kind === 'workbook' ? await child.createWorkbookAsync(data) : await child.createDocumentAsync(data)
        if (model.kind === 'workbook') {
          applyDisplayTarget(model)
          model = child.getWorkbookModel(embedding.childId) ?? model
        }
        view = { parentId: unitId, embedding, mode: 'snapshot', model, revision, active, dispose: close }
      } else {
        plugin = new OfficeServerPlugin(child, {
          baseUrl: this.client.baseUrl, token: this.options.token, fetch: this.options.fetch,
          timeoutMs: this.options.timeoutMs, maxResponseBytes: this.options.maxResponseBytes,
          journal: this.options.journal, databaseName: this.options.databaseName,
        }, [...this.embeddingAncestors, unitId])
        await plugin.open(embedding.childId)
        const workbook = child.getWorkbookModel(embedding.childId)
        applyDisplayTarget(workbook)
        const kind = workbook ? 'workbook' : 'document'
        view = { parentId: unitId, embedding, mode: 'reference', studio: child, plugin, kind, active, dispose: close }
      }
      current()
      this.embeddedViews.add(view)
      if (source !== unitId) recheck = setTimeout(() => { void revalidateSource() }, 15_000)
      return view
    } catch (error) {
      close()
      throw error
    }
  }

  private closeEmbeddings(unitId: string, embeddingId?: string): void {
    for (const view of this.embeddedViews) {
      if (view.parentId === unitId && (embeddingId === undefined || view.embedding.embeddingId === embeddingId)) view.dispose()
    }
  }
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
  /** Chat is scoped to this connection and never enters content undo history. */
  members(unitId: string): OfficeMembersSession {
    this.current()
    const binding = this.units.get(unitId), userId = this.studio.currentUserId
    const current = (manage = false) => {
      this.current()
      if (!binding || this.units.get(unitId) !== binding || this.studio.currentUserId !== userId)
        throw new OfficeServerError('MEMBERS_CLOSED', '成员目录的文档连接或用户已改变。')
      if (!binding.policy.capabilities.view || this.state.blockedViews[unitId] || manage && !binding.policy.capabilities.manage)
        throw new OfficeServerError('PERMISSION_DENIED', '没有访问成员目录或管理外部访问的权限。', 403)
      assertSyncPolicyAction(binding.policy, manage ? 'manage' : 'view')
    }
    current()
    let session = this.directories.get(unitId)
    if (!session) {
      session = new OfficeMembersSession(this.client, unitId, current, state => { this.state.directories[unitId] = state })
      this.directories.set(unitId, session)
    }
    return session
  }
  private closeMembers(unitId: string): void {
    this.directories.get(unitId)?.dispose(); this.directories.delete(unitId); delete this.state.directories[unitId]; delete this.state.identities[unitId]
  }
  chat(unitId: string): OfficeChatSession {
    this.current()
    const binding = this.units.get(unitId), userId = this.studio.currentUserId
    const current = () => {
      this.current()
      if (!binding || this.units.get(unitId) !== binding || this.studio.currentUserId !== userId)
        throw new OfficeServerError('CHAT_CLOSED', '聊天的文档连接或用户已改变。')
      if (!binding.policy.capabilities.view || !binding.policy.capabilities.chat)
        throw new OfficeServerError('PERMISSION_DENIED', '当前用户没有聊天权限。', 403)
      if (this.state.blockedViews[unitId]) throw new OfficeServerError('PERMISSION_DENIED', '聊天所属文档的查看权限已失效。', 403)
      assertSyncPolicyAction(binding.policy, 'chat')
    }
    current()
    let chat = this.chats.get(unitId)
    if (!chat) {
      chat = new OfficeChatSession(this.client, unitId, userId, current, state => { this.state.chat[unitId] = state })
      this.chats.set(unitId, chat)
    }
    return chat
  }
  private closeChat(unitId: string): void {
    this.chats.get(unitId)?.dispose(); this.chats.delete(unitId); delete this.state.chat[unitId]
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
    if (this.session(unitId) !== session) throw new OfficeServerError('SYNC_NOT_READY', '恢复版本前文档连接已更换。')
    const state = session.state
    if (state.status !== 'ready' || state.pendingCount) throw new OfficeServerError('SYNC_NOT_READY', '请先同步尚未确认的编辑，再恢复历史版本。')
    let requests = this.restoreRequests.get(session)
    if (!requests) { requests = new Map(); this.restoreRequests.set(session, requests) }
    const request = requests.get(revision) ?? {
      requestId: crypto.randomUUID(), clientId: 'history-' + crypto.randomUUID(), sourceRevision: revision, baseServerRevision: state.serverRevision,
    }
    requests.set(revision, request)
    const acknowledged = await this.client.restore(unitId, request).catch(error => {
      if (error instanceof OfficeServerError && error.status >= 400 && error.status < 500 && ![408, 429].includes(error.status) && !error.retryable
        && requests.get(revision) === request) requests.delete(revision)
      throw error
    })
    if (acknowledged.unitId !== unitId || acknowledged.transactionId !== request.requestId || acknowledged.clientId !== request.clientId
      || acknowledged.baseServerRevision !== request.baseServerRevision || acknowledged.serverRevision <= request.baseServerRevision) {
      throw new OfficeServerError('PROTOCOL_INVALID', '历史恢复确认与已发送请求不一致。')
    }
    if (this.session(unitId) === session) {
      await session.synchronize()
      if (this.session(unitId) === session && session.state.serverRevision < acknowledged.serverRevision) await session.synchronize()
      if (this.session(unitId) === session) {
        if (session.state.serverRevision < acknowledged.serverRevision) {
          throw new OfficeServerError('SYNC_NOT_READY', '服务端已恢复版本，本地尚未同步到该确认版本。', 0, true)
        }
        await this.refresh(unitId)
      }
    }
    if (requests.get(revision) === request) requests.delete(revision)
  }
  async flush(unitId?: string): Promise<void> {
    this.current()
    if (unitId) { const binding = this.units.get(unitId); if (!binding) throw new OfficeServerError('SYNC_NOT_READY', '文档未连接后端。'); await binding.session.flush(); return }
    for (const binding of this.units.values()) await binding.session.flush()
  }
  disconnect(unitId: string): void {
    const binding = this.units.get(unitId); if (!binding) return
    this.closeEmbeddings(unitId); this.closeChat(unitId)
    this.units.delete(unitId); binding.session.dispose(); binding.release(); this.bound.delete(unitId); this.state.clear(unitId)
    const presence = binding.presence.close()
    this.retiringPresence.add(presence)
    void presence.then(() => this.retiringPresence.delete(presence))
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
    this.subscriptions.splice(0)
    void Promise.all(this.retiringPresence).finally(() => this.client.dispose())
    if (this.ownsJournal) void Promise.all(sessions.map(session => session.drained())).then(() => this.journal.dispose(), () => this.journal.dispose())
  }
}
