import { OfficeServerClient } from './office-server-client'
import { cloneSyncValue, decodeSyncMutation, OfficeServerError, syncRecord, type SyncChangeset, type SyncMutation, type SyncRecord, type SyncRequest, type SyncSnapshot, type SyncValue } from './office-server-protocol'
import { applySyncMutations, diffSyncModels, prepareSyncTransaction, rebaseSyncMutations, syncEquivalent } from './sync-mutations'
import { withSheetThreadSyncIdentities } from './sync-content-model'
import { rebaseLiteralSheetCells } from './sync-sheet-cells'
import { decodeSyncJournal, type SyncJournal, type SyncJournalRecord, type SyncPendingChange, type SyncRecovery } from './sync-journal'
import { decodeSyncLinkedRequest, type SyncLinkedRequest, type SyncLinkedChangeset } from './sync-linked-protocol'
import type { HistorySnapshotPublication } from '../../platform/history/history-types'

export type SyncConnectionStatus = 'connecting' | 'ready' | 'syncing' | 'offline' | 'conflict' | 'error' | 'closed'
export interface SyncConnectionState { status: SyncConnectionStatus; unitId: string; serverRevision: number; pendingCount: number; durable: boolean; error?: OfficeServerError }
export interface SyncUnitHost { read(): SyncRecord; publish(model: SyncRecord): void | Promise<void>; assertCurrent(): void; markSaved?(): void }
export interface SyncUnitSessionOptions {
  client: OfficeServerClient; journal: SyncJournal; userId: string; unitId: string; host: SyncUnitHost
  onState?: (state: SyncConnectionState) => void
  onEvents?: (events: readonly SyncValue[], resyncRequired: boolean) => void
  onPolicyGeneration?: (generation: number) => void | Promise<void>
  onViewRejected?: (reason: OfficeServerError) => void | Promise<void>
  onWriteForbidden?: () => Promise<void>
  beforeSynchronize?: () => Promise<void>
  beforeReceive?: () => Promise<void>
  beforeSubmit?: (request: SyncRequest, signal: AbortSignal, confirmed: SyncSnapshot) => Promise<void>
  validatePending?: (before: SyncRecord, after: SyncRecord) => void
  linkedSession?: (unitId: string) => SyncUnitSession | undefined
}
function serverError(error: unknown): OfficeServerError {
  return error instanceof OfficeServerError ? error : new OfficeServerError('SYNC_FAILED', error instanceof Error ? error.message : '文档同步失败。')
}
function delay(milliseconds: number, signal: AbortSignal): Promise<void> {
  return new Promise(resolve => { const finish = () => { clearTimeout(timer); signal.removeEventListener('abort', finish); resolve() }, timer = setTimeout(finish, milliseconds); signal.addEventListener('abort', finish, { once: true }); if (signal.aborted) finish() })
}
/** One immutable submitted request at a time. Local edits remain separate
 * pending mutations while the acknowledged model advances in revision order. */
export class SyncUnitSession {
  private static readonly linkedRequests = new WeakMap<OfficeServerClient, Map<string, Promise<SyncLinkedChangeset>>>()
  private confirmed?: SyncSnapshot
  private pending: SyncPendingChange[] = []
  private recoveries: SyncRecovery[] = []
  private displayed?: SyncRecord
  private clientId: string = crypto.randomUUID()
  private readonly lifetime = new AbortController()
  private releaseJournal?: () => void
  private persistence: Promise<void> = Promise.resolve()
  private closing?: Promise<void>
  private work?: Promise<void>
  private watching = false
  private publishing = false
  private observeAfterPublication = false
  private dirtyVersion = 0
  private durableVersion = 0
  private waitingForLinked = false
  private recovering = false
  private linkedPersistenceFailure?: readonly SyncUnitSession[]
  private stateValue: SyncConnectionState
  private readonly options: SyncUnitSessionOptions;
  constructor(options: SyncUnitSessionOptions) {
    this.options = options;
     this.stateValue = { status: 'connecting', unitId: options.unitId, serverRevision: 0, pendingCount: 0, durable: false } }
  get state(): SyncConnectionState { return { ...this.stateValue } }
  get blocked(): boolean { return this.recovering || ['conflict', 'error', 'closed'].includes(this.stateValue.status) }
  /** Includes linked queues reached through another open participant, without
   * cloning document snapshots for a conflict-dialog membership label. */
  linkedUnitIds(): readonly string[] {
    const ids = new Set<string>([this.options.unitId])
    for (const id of ids) {
      const session = id === this.options.unitId ? this : this.options.linkedSession?.(id)
      for (const item of session?.pending ?? []) for (const member of item.linked?.unitIds ?? []) ids.add(member)
      if (ids.size > 100) throw new OfficeServerError('RESOURCE_LIMIT', '关联队列文档超过共同恢复预算。')
    }
    return [...ids]
  }
  private current(): void {
    if (this.lifetime.signal.aborted) throw new OfficeServerError('DISPOSED', '文档同步已释放。')
    this.options.host.assertCurrent()
  }
  private stateChanged(status: SyncConnectionStatus, error?: OfficeServerError): void {
    if (this.stateValue.status === 'closed' && status !== 'closed') return
    this.stateValue = { status, unitId: this.options.unitId, serverRevision: this.confirmed?.revision ?? 0, pendingCount: this.pending.length,
      durable: this.durableVersion === this.dirtyVersion, ...(error ? { error } : {}) }
    this.options.onState?.(this.state)
  }
  private record(): SyncJournalRecord {
    if (!this.confirmed) throw new OfficeServerError('SYNC_NOT_READY', '尚未取得已确认文档。')
    return decodeSyncJournal(cloneSyncValue({ version: 1, server: this.options.client.baseUrl, userId: this.options.userId, unitId: this.options.unitId,
      clientId: this.clientId, confirmed: this.confirmed, pending: this.pending, ...(this.recoveries.length ? { recoveries: this.recoveries } : {}) }, 256 * 1024 * 1024))
  }
  private persist(value = this.record()): Promise<void> {
    if (this.linkedPersistenceFailure) return Promise.reject(new OfficeServerError('OFFLINE_BATCH_RETRY', '联合日志写入失败，需要共同重试所有参与文档。'))
    const version = ++this.dirtyVersion
    const task = this.persistence.then(() => {
      // A write may already be queued when an earlier joint batch fails.
      // Recheck at execution, before it could persist one side by itself.
      if (this.linkedPersistenceFailure) throw new OfficeServerError('OFFLINE_BATCH_RETRY', '联合日志写入失败，需要共同重试所有参与文档。')
      return this.options.journal.write(value)
    }).then(() => { this.durableVersion = version })
    // Keep every failure observable to the caller and prevent a rejected promise
    // from disabling later explicit recovery writes.
    this.persistence = task.catch(error => { this.stateChanged('error', serverError(error)) })
    return task
  }
  /** Reserve every owner's persistence chain synchronously. A later ordinary
   * edit can never overwrite the batch with a record captured before it. */
  private static persistLinked(sessions: readonly SyncUnitSession[], records = sessions.map(session => session.record()), active: () => boolean = () => true): Promise<void> {
    const journal = sessions[0]!.options.journal
    if (!journal.writeBatch) throw new OfficeServerError('OFFLINE_BATCH_UNAVAILABLE', '联合编辑需要支持原子批量写入的离线日志。')
    const versions = sessions.map(session => ++session.dirtyVersion)
    const task = Promise.all(sessions.map(session => session.persistence)).then(async () => {
      if (sessions.some(session => session.linkedPersistenceFailure?.some(owner => !sessions.includes(owner)))) throw new OfficeServerError('OFFLINE_BATCH_RETRY', '联合日志恢复必须包含所有失败的关联文档。')
      const applied = active()
      if (applied) await journal.writeBatch!(records)
      sessions.forEach((session, index) => {
        if (applied || !session.linkedPersistenceFailure) session.durableVersion = versions[index]!
        if (applied) session.linkedPersistenceFailure = undefined
      })
    })
    const settled = task.catch(error => {
      const affected = [...new Set(sessions.flatMap(session => [session, ...(session.linkedPersistenceFailure ?? [])]))]
      for (const session of affected) { session.linkedPersistenceFailure = affected; session.failed(error) }
    })
    for (const session of sessions) session.persistence = settled
    return task
  }
  private static assertLinked(sessions: readonly SyncUnitSession[]): void {
    const first = sessions[0]
    if (!first || sessions.length < 2 || sessions.length > 100 || new Set(sessions.map(session => session.options.unitId)).size !== sessions.length) throw new OfficeServerError('SYNC_IDENTITY', '联合编辑需要不同的参与文档。')
    if (!first.options.journal.writeBatch) throw new OfficeServerError('OFFLINE_BATCH_UNAVAILABLE', '联合编辑需要支持原子批量写入的离线日志。')
    for (const session of sessions) {
      session.current()
      if (!session.confirmed || !session.displayed || session.blocked) throw session.state.error ?? new OfficeServerError('SYNC_LINKED_WAIT', '参与文档尚未准备好共同编辑。')
      if (session.options.client !== first.options.client || session.options.journal !== first.options.journal || session.options.userId !== first.options.userId) throw new OfficeServerError('SYNC_IDENTITY', '联合编辑必须使用同一服务、身份和离线日志。')
    }
    if (new Set(sessions.flatMap(session => [...session.linkedUnitIds()])).size > 100) throw new OfficeServerError('RESOURCE_LIMIT', '新增关联编辑会超过共同恢复文档预算。')
  }
  /** Called before model publication; commit runs after every author candidate
   * validates. Rollback cancels the deferred durable write and restores queues. */
  static prepareLinked(sessions: readonly SyncUnitSession[], label: string): HistorySnapshotPublication {
    SyncUnitSession.assertLinked(sessions)
    for (const session of sessions) session.observe()
    SyncUnitSession.assertLinked(sessions)
    if (sessions.some(session => session.pending.length >= 10_000)) throw new OfficeServerError('RESOURCE_LIMIT', '参与文档的离线编辑队列已满。')
    const previous = sessions.map(session => ({ session, pending: session.pending, displayed: session.displayed }))
    const transactionId = crypto.randomUUID(), clientId = crypto.randomUUID(), unitIds = sessions.map(session => session.options.unitId)
    let committed = false
    return {
      check: () => SyncUnitSession.assertLinked(sessions),
      commit: () => {
        SyncUnitSession.assertLinked(sessions)
        const candidates = sessions.map(session => {
          const local = session.localContent(), mutations = diffSyncModels(session.displayed!, local)
          session.options.validatePending?.(session.displayed!, local)
          return { session, local, mutations }
        })
        if (!candidates.some(candidate => candidate.mutations.length)) return
        // Empty participants still share the confirmation boundary. A remote
        // rebase can also turn a previously effective member into a no-op.
        for (const candidate of candidates) {
          candidate.session.pending = [...candidate.session.pending, { transactionId, mutations: candidate.mutations, label, linked: { clientId, unitIds } }]
          candidate.session.displayed = candidate.local
        }
        const records = sessions.map(session => session.record())
        committed = true
        void SyncUnitSession.persistLinked(sessions, records, () => committed).then(() => {
          if (!committed) return
          for (const session of sessions) { if (!session.blocked) session.stateChanged('syncing'); void session.synchronize().catch(error => session.failed(error)) }
        }).catch(() => { /* The shared persistence chain reports all owners. */ })
      },
      rollback: () => {
        committed = false
        for (const saved of previous) { saved.session.pending = saved.pending; saved.session.displayed = saved.displayed }
      },
    }
  }
  private async sealLinked(first: SyncPendingChange): Promise<SyncLinkedRequest | undefined> {
    if (first.linked!.request) return first.linked!.request
    const sessions = first.linked!.unitIds.map(id => this.options.linkedSession?.(id))
    if (sessions.some(session => !session?.confirmed || session.blocked || session.pending[0]?.transactionId !== first.transactionId)) return
    const owners = sessions as SyncUnitSession[]
    SyncUnitSession.assertLinked(owners)
    const participants = owners.map(session => {
      const item = session.pending[0]!, before = session.confirmed!.model
      if (!item.linked || item.linked.clientId !== first.linked!.clientId || !syncEquivalent(item.linked.unitIds, first.linked!.unitIds)) throw new OfficeServerError('OFFLINE_IDENTITY', '联合队列成员不一致。')
      session.options.validatePending?.(before, withSheetThreadSyncIdentities(applySyncMutations(before, item.mutations)))
      return { unitId: session.options.unitId, clientId: session.clientId, baseServerRevision: session.confirmed!.revision, mutations: item.mutations, ...(item.label ? { label: item.label } : {}) }
    })
    const request = decodeSyncLinkedRequest({ protocolVersion: 1, clientId: first.linked!.clientId, transactionId: first.transactionId, participants })
    for (const session of owners) session.pending[0]!.linked = { ...session.pending[0]!.linked!, request }
    await SyncUnitSession.persistLinked(owners)
    return request
  }
  private submitLinked(request: SyncLinkedRequest): Promise<SyncLinkedChangeset> {
    let requests = SyncUnitSession.linkedRequests.get(this.options.client)
    if (!requests) { requests = new Map(); SyncUnitSession.linkedRequests.set(this.options.client, requests) }
    const key = JSON.stringify([request.clientId, request.transactionId]), existing = requests.get(key)
    if (existing) return existing
    const task = this.options.client.submitLinked(request, { signal: this.lifetime.signal }).finally(() => requests!.delete(key))
    requests.set(key, task)
    return task
  }
  private localContent(): SyncRecord { return withSheetThreadSyncIdentities(this.options.host.read()) }
  private optimistic(): SyncRecord {
    let model = this.confirmed!.model
    for (const item of this.pending) model = withSheetThreadSyncIdentities(applySyncMutations(model, item.mutations))
    return model
  }
  private async publish(): Promise<void> {
    this.current()
    const model = this.optimistic()
    if (this.displayed && syncEquivalent(this.displayed, model)) return
    this.publishing = true
    try {
      // A confirmed signed snapshot may be a historical restore. Unconfirmed
      // local edits must still pass the current policy against that snapshot.
      if (this.pending.length) this.options.validatePending?.(this.confirmed!.model, model)
      const publication = this.options.host.publish(model)
      if (publication) { await publication; this.current() }
      const actual = this.localContent()
      // Author normalizers may add defaults or reconcile imported resources.
      // Those are real candidate changes and must be confirmed as a new local
      // transaction; assigning the normalized view to confirmed would invent a
      // server revision which was never persisted.
      const normalized = diffSyncModels(model, actual)
      if (normalized.length) {
        if (this.pending.length >= 10_000) throw new OfficeServerError('RESOURCE_LIMIT', '规范化同步内容超过待确认队列预算。')
        this.pending.push({ transactionId: crypto.randomUUID(), mutations: normalized, label: '同步模型规范化' })
        this.displayed = actual
        void this.persist().then(() => this.synchronize()).catch(error => this.failed(error))
      } else this.displayed = actual
    }
    finally {
      this.publishing = false
      if (this.observeAfterPublication) {
        this.observeAfterPublication = false
        this.observe()
      }
    }
  }
  /** keepLocal explicitly imports an already open local author into the queue;
   * otherwise mismatching local content is retained and reported as a conflict. */
  async open(snapshot: SyncSnapshot, keepLocal = false): Promise<void> {
    this.current()
    if (this.confirmed || snapshot.unitId !== this.options.unitId) throw new OfficeServerError('SYNC_IDENTITY', '文档同步身份不匹配或重复打开。')
    this.releaseJournal = await this.options.journal.acquire?.(this.options.client.baseUrl, this.options.userId, snapshot.unitId)
    try {
      const cached = await this.options.journal.read(this.options.client.baseUrl, this.options.userId, snapshot.unitId)
      this.current()
      if (cached) { this.confirmed = { ...cached.confirmed, model: withSheetThreadSyncIdentities(cached.confirmed.model) }; this.pending = cached.pending; this.clientId = cached.clientId; this.recoveries = cached.recoveries ?? [] }
      else this.confirmed = { ...snapshot, model: withSheetThreadSyncIdentities(snapshot.model) }
      const local = this.localContent(), optimistic = this.optimistic()
      this.displayed = local
      if (!syncEquivalent(local, optimistic)) {
        const sameRemote = syncEquivalent(local, withSheetThreadSyncIdentities(snapshot.model))
        if (cached && !sameRemote) throw new OfficeServerError('LOCAL_RECOVERY_CONFLICT', '当前作者和持久离线内容不同，两份内容均已保留。', 409)
        if (keepLocal && !cached) this.pending.push({ transactionId: crypto.randomUUID(), mutations: diffSyncModels(optimistic, local), label: '导入本地编辑' })
        else if (!cached && !sameRemote) throw new OfficeServerError('LOCAL_RECOVERY_CONFLICT', '当前文档与已确认版本不同，请明确采用本地或服务端内容。', 409)
      }
      await this.persist()
      await this.publish()
      this.stateChanged(this.pending.length ? 'syncing' : 'ready')
      await this.synchronize()
      this.watch()
    } catch (error) {
      const failure = serverError(error)
      if (failure.retryable && this.confirmed && this.displayed) { this.stateChanged('offline', failure); this.watch(); return }
      if (this.confirmed && this.displayed && failure.status === 409) {
        this.recoveries.push({ recoveryId: crypto.randomUUID(), timestamp: Date.now(), confirmed: this.confirmed, pending: this.pending, local: this.displayed })
        await this.persist(); this.stateChanged('conflict', failure); return
      }
      this.stateChanged('error', failure); this.releaseJournal?.(); this.releaseJournal = undefined
      throw error
    }
  }
  observe(label?: string): void {
    if (this.publishing) { this.observeAfterPublication = true; return }
    if (!this.confirmed || !this.displayed || this.lifetime.signal.aborted) return
    try {
      this.current()
      const write = this.enqueueLocal(this.localContent(), label)
      if (!write) return
      if (!this.blocked) this.stateChanged('syncing')
      void write.then(() => this.synchronize()).catch(error => this.failed(error))
    } catch (error) { this.failed(error) }
  }
  private enqueueLocal(local: SyncRecord, label?: string): Promise<void> | undefined {
    const previous = this.displayed
    if (!previous) return
    const mutations = diffSyncModels(previous, local)
    if (!mutations.length) return
    if (this.pending.length >= 10_000) throw new OfficeServerError('RESOURCE_LIMIT', '离线编辑队列超过预算，当前内容仍保留在工作台。')
    this.pending.push({ transactionId: crypto.randomUUID(), mutations, ...(label ? { label } : {}) })
    this.displayed = local
    try { return this.persist() }
    catch (error) {
      this.pending.pop()
      this.displayed = previous
      throw error
    }
  }
  private failed(error: unknown): void {
    if (this.lifetime.signal.aborted) return
    const failure = serverError(error)
    this.stateChanged(failure.status === 409 ? 'conflict' : failure.retryable ? 'offline' : 'error', failure)
  }
  private accept(changeset: SyncChangeset): void {
    const confirmed = this.confirmed!
    if (changeset.unitId !== confirmed.unitId || changeset.serverRevision !== confirmed.revision + 1) throw new OfficeServerError('REVISION_GAP', '服务端增量版本不连续。', 409)
    const acknowledged = changeset.clientId === this.clientId ? this.pending.findIndex(item => item.transactionId === changeset.transactionId) : -1
    let nextPending = this.pending.map(item => ({ ...item }))
    if (acknowledged >= 0) {
      if (acknowledged !== 0 || !nextPending[0]!.request && !nextPending[0]!.linked?.request) throw new OfficeServerError('ACK_IDENTITY', '服务端确认了未发送或乱序的本地事务。', 409)
      if (!syncEquivalent(applySyncMutations(confirmed.model, nextPending[0]!.mutations), applySyncMutations(confirmed.model, changeset.mutations))) throw new OfficeServerError('ACK_CONTENT', '服务端确认与本地重基内容不同。', 409)
      nextPending.shift()
    } else {
      let remote: SyncMutation[] = changeset.mutations
      let originalModel = confirmed.model, updatedModel = applySyncMutations(confirmed.model, remote)
      nextPending = nextPending.map(item => {
        const original = prepareSyncTransaction(originalModel, item.mutations), local = original.mutations,
          localIdentity = { clientId: this.clientId, transactionId: item.transactionId }
        const aligned = rebaseLiteralSheetCells(originalModel, updatedModel, local, syncEquivalent)
        const mutations = aligned ?? rebaseSyncMutations(local, remote, localIdentity, changeset)
        const updated = prepareSyncTransaction(updatedModel, mutations)
        const ontoLocal = aligned ? diffSyncModels(original.model, updated.model)
          : rebaseSyncMutations(remote, local, changeset, localIdentity)
        remote = prepareSyncTransaction(original.model, ontoLocal).mutations
        originalModel = original.model; updatedModel = updated.model
        return { ...item, mutations: updated.mutations }
      })
    }
    const model = withSheetThreadSyncIdentities(applySyncMutations(confirmed.model, changeset.mutations))
    let optimistic = model
    for (const item of nextPending) optimistic = applySyncMutations(optimistic, item.mutations)
    syncRecord(optimistic)
    this.confirmed = { protocolVersion: 1, unitId: confirmed.unitId, revision: changeset.serverRevision, model, timestamp: changeset.timestamp }
    this.pending = nextPending.filter(item => item.request || item.linked || item.mutations.length)
  }
  private async readWithViewCheck<T>(request: Promise<T>, checkForbidden = true): Promise<T> {
    try { return await request }
    catch (error) {
      if (!this.lifetime.signal.aborted && error instanceof OfficeServerError) {
        if (error.status === 401 || checkForbidden && error.status === 403) await this.options.onViewRejected?.(error)
        else if (error.status === 403) await this.options.onWriteForbidden?.()
      }
      throw error
    }
  }

  private async pull(): Promise<void> {
    let pages = 0
    for (;;) {
      this.current()
      const revision = this.confirmed!.revision
      const page = await this.readWithViewCheck(this.options.client.changesets(this.options.unitId, revision, { signal: this.lifetime.signal }))
      this.current()
      if (page.unitId !== this.options.unitId || page.afterRevision !== revision || page.revision < revision || page.hasMore && !page.changesets.length) throw new OfficeServerError('PROTOCOL_INVALID', '后端增量分页不匹配。')
      if (page.changesets.length && this.options.beforeReceive) { await this.options.beforeReceive(); this.current() }
      this.observe()
      const previous = { confirmed: this.confirmed, pending: this.pending }
      try { for (const changeset of page.changesets) this.accept(changeset) }
      catch (error) { this.confirmed = previous.confirmed; this.pending = previous.pending; throw error }
      if (page.changesets.length) { await this.persist(); await this.publish() }
      if (!page.hasMore) { if (this.confirmed!.revision !== page.revision) throw new OfficeServerError('REVISION_GAP', '服务端增量未覆盖声明的当前版本。'); return }
      if (++pages > 10_000) throw new OfficeServerError('RESOURCE_LIMIT', '缺失增量超过恢复预算。')
    }
  }
  synchronize(): Promise<void> {
    if (this.work) return this.work
    if (this.blocked || !this.confirmed) return Promise.reject(this.stateValue.error ?? new OfficeServerError('SYNC_NOT_READY', '文档同步当前不可执行。'))
    this.work = (async () => {
      this.waitingForLinked = false
      this.current(); await this.persistence
      if (this.blocked) throw this.stateValue.error ?? new OfficeServerError('SYNC_BLOCKED', '同步被阻止。')
      await this.options.beforeSynchronize?.(); this.current()
      await this.pull()
      while (this.pending.length) {
        this.current()
        if (this.blocked) throw this.stateValue.error ?? new OfficeServerError('SYNC_BLOCKED', '同步被阻止。')
        const first = this.pending[0]!
        if (first.linked) {
          const request = await this.sealLinked(first)
          if (!request) { this.waitingForLinked = true; this.stateChanged('syncing'); return }
          await this.persistence; this.current()
          if (this.blocked) throw this.stateValue.error ?? new OfficeServerError('SYNC_BLOCKED', '联合日志尚未持久化。')
          const receipt = await this.submitLinked(request)
          this.current()
          if (receipt.changesets.some(change => change.userId !== this.options.userId)) throw new OfficeServerError('ACK_IDENTITY', '联合确认的用户身份不匹配。', 409)
          const acknowledgement = receipt.changesets.find(change => change.unitId === this.options.unitId)!
          if (acknowledgement.serverRevision === this.confirmed!.revision + 1) { this.accept(acknowledgement); await this.persist(); await this.publish() }
          else await this.pull()
          if (this.pending[0]?.transactionId === first.transactionId) throw new OfficeServerError('ACK_MISSING', '联合确认未出现在当前文档的持久日志中。', 409)
          continue
        }
        if (!first.request && !first.mutations.length) { this.pending.shift(); await this.persist(); continue }
        if (!first.request) {
          const before = this.confirmed!.model
          this.options.validatePending?.(before, withSheetThreadSyncIdentities(applySyncMutations(before, first.mutations)))
          first.request = { protocolVersion: 1, clientId: this.clientId, transactionId: first.transactionId, baseServerRevision: this.confirmed!.revision,
            mutations: first.mutations.map(decodeSyncMutation), ...(first.label ? { label: first.label } : {}) }
          await this.persist()
        }
        // A retry sends this exact persisted request, including its original
        // base revision. The server owns idempotency and canonical rebase.
        if (this.options.beforeSubmit) { await this.readWithViewCheck(this.options.beforeSubmit(first.request, this.lifetime.signal, this.confirmed!), false); this.current() }
        const acknowledgement = await this.readWithViewCheck(this.options.client.submit(this.options.unitId, first.request, { signal: this.lifetime.signal }), false)
        this.current()
        if (acknowledgement.clientId !== first.request.clientId || acknowledgement.transactionId !== first.transactionId || acknowledgement.userId !== this.options.userId) throw new OfficeServerError('ACK_IDENTITY', '事务确认身份不匹配。', 409)
        if (acknowledgement.serverRevision === this.confirmed!.revision + 1) {
          if (this.options.beforeReceive) { await this.options.beforeReceive(); this.current(); this.observe() }
          this.accept(acknowledgement); await this.persist(); await this.publish()
        }
        else await this.pull()
        if (this.pending[0]?.transactionId === first.transactionId) throw new OfficeServerError('ACK_MISSING', '已接收的确认未出现在持久增量日志中。', 409)
      }
      await this.persist()
      if (!this.pending.length) { this.options.host.markSaved?.(); this.stateChanged('ready') }
    })().catch(error => { this.failed(error); throw error }).finally(() => {
      this.work = undefined
      if (this.pending.length && !this.waitingForLinked && this.stateValue.status === 'syncing' && !this.lifetime.signal.aborted) queueMicrotask(() => { void this.synchronize().catch(error => this.failed(error)) })
    })
    return this.work
  }
  private watch(): void {
    if (this.watching || this.lifetime.signal.aborted) return
    this.watching = true
    void (async () => {
      let cursor = 0, sessionId: string | undefined, failures = 0
      while (!this.lifetime.signal.aborted && !this.blocked) {
        try {
          if (this.pending.length || this.stateValue.status === 'offline') await this.synchronize()
          const page = await this.readWithViewCheck(this.options.client.events(this.options.unitId, cursor, sessionId, { signal: this.lifetime.signal }))
          this.current(); cursor = page.cursor; sessionId = page.sessionId
          await this.options.onPolicyGeneration?.(page.permissionGeneration)
          this.current()
          // Events only trigger a reliable changeset pull. They never modify
          // confirmed content or declare a version persisted on their own.
          if (page.revision !== this.confirmed!.revision || page.resyncRequired) await this.synchronize()
          this.current()
          this.options.onEvents?.(page.events, page.resyncRequired); failures = 0
        } catch (error) {
          this.failed(error)
          if (this.blocked || this.lifetime.signal.aborted) break
          await delay(Math.min(30_000, 1000 * 2 ** Math.min(failures++, 5)), this.lifetime.signal)
        }
      }
    })().finally(() => { this.watching = false })
  }
  /** Explicitly retry transport/storage failures; conflicts preserve both sides
   * until the caller supplies a merge through the normal content commands. */
  async retry(): Promise<void> {
    this.current()
    if (this.stateValue.status === 'conflict') throw this.stateValue.error
    if (this.linkedPersistenceFailure) {
      const sessions = this.linkedPersistenceFailure
      for (const session of sessions) session.current()
      await SyncUnitSession.persistLinked(sessions)
      for (const session of sessions) { session.stateChanged('syncing'); await session.publish() }
      const results = await Promise.allSettled(sessions.map(session => session.synchronize()))
      for (const session of sessions) session.watch()
      const failure = results.find(result => result.status === 'rejected')
      if (failure?.status === 'rejected') throw failure.reason
      return
    }
    this.stateChanged('syncing'); await this.persist(); await this.publish(); await this.synchronize(); this.watch()
  }
  /** Opening another participant wakes parked queues without a polling loop. */
  resumeLinked(): void {
    if (this.waitingForLinked && !this.blocked && !this.work) void this.synchronize().catch(error => this.failed(error))
  }
  async flush(): Promise<void> {
    this.current(); this.observe()
    for (;;) {
      await this.persist(); await this.synchronize()
      if (!this.pending.length) return
      if (!this.waitingForLinked) continue
      const first = this.pending[0]!, ids = first.linked?.unitIds ?? []
      const members = ids.map(id => this.options.linkedSession?.(id))
      if (members.length < 2 || members.some(member => !member || member.state.status === 'closed')) throw new OfficeServerError('SYNC_LINKED_WAIT', '联合编辑等待参与文档重新连接。', 0, true)
      const owners = members as SyncUnitSession[], position = () => owners.map(owner => [owner.confirmed?.revision, owner.pending.length])
      const before = position()
      const outcomes = await Promise.allSettled(owners.map(owner => owner.synchronize()))
      const failure = outcomes.find(outcome => outcome.status === 'rejected')
      if (failure?.status === 'rejected') throw failure.reason
      if (this.pending[0] === first && !first.linked?.request && syncEquivalent(before, position())) throw new OfficeServerError('SYNC_LINKED_WAIT', '联合编辑正在等待其他关联文档完成同步。', 0, true)
    }
  }
  recoverySnapshot(): SyncJournalRecord & { local: SyncRecord } { return { ...this.record(), local: this.localContent() } }
  /** The caller explicitly chooses a merged author. Old immutable requests and
   * local content are archived durably before changing either the live author
   * or the active queue. Server history is advanced by a new transaction. */
  async resolveConflict(choice: 'remote' | 'local' | SyncRecord): Promise<void> {
    this.current()
    if (this.stateValue.status !== 'conflict' && this.stateValue.status !== 'error') throw new OfficeServerError('SYNC_NOT_CONFLICTED', '当前没有需要合并的同步冲突。')
    if (this.pending.some(item => item.linked)) {
      if (typeof choice !== 'string') throw new OfficeServerError('SYNC_LINKED_CHOICES', '联合冲突需要为每个参与文档提供合并内容，请使用 resolveLinkedConflict。')
      return this.resolveLinkedConflict(choice)
    }
    if (this.work) await this.work.catch(() => undefined)
    await this.persistence
    const local = this.localContent(), old = this.record()
    const source = await this.readWithViewCheck(this.options.client.snapshot(this.options.unitId, undefined, { signal: this.lifetime.signal }))
    const latest = { ...source, model: withSheetThreadSyncIdentities(source.model) }
    this.current()
    if (!syncEquivalent(local, this.localContent())) throw new OfficeServerError('LOCAL_RECOVERY_CONFLICT', '选择合并内容期间本地作者已更改。', 409)
    const desired = choice === 'remote' ? latest.model : choice === 'local' ? local : choice
    if (desired.id !== latest.unitId || desired.kind !== latest.model.kind) throw new OfficeServerError('SYNC_IDENTITY', '合并后的内容身份无效。')
    const mutations = diffSyncModels(latest.model, desired), pending: SyncPendingChange[] = mutations.length
      ? [{ transactionId: crypto.randomUUID(), mutations, label: '合并同步冲突' }] : []
    const recovery: SyncRecovery = { recoveryId: crypto.randomUUID(), timestamp: Date.now(), confirmed: old.confirmed, pending: old.pending, local }
    const next = decodeSyncJournal(cloneSyncValue({ ...old, confirmed: latest, pending, recoveries: [...this.recoveries, recovery] }, 256 * 1024 * 1024))
    await this.persist(next); this.current()
    this.confirmed = latest; this.pending = pending; this.recoveries = next.recoveries ?? []
    await this.publish(); this.stateChanged('syncing')
    await this.synchronize(); this.watch()
  }
  /** Resolve the entire connected queue component. Discarding only one side of
   * a cut would turn a deliberate remote/local choice into document data loss. */
  async resolveLinkedConflict(choices: 'remote' | 'local' | Readonly<Record<string, 'remote' | 'local' | SyncRecord>>): Promise<void> {
    this.current()
    if (this.stateValue.status !== 'conflict' && this.stateValue.status !== 'error') throw new OfficeServerError('SYNC_NOT_CONFLICTED', '当前没有需要合并的同步冲突。')
    const owners = new Map<string, SyncUnitSession>([[this.options.unitId, this]])
    for (const session of owners.values()) for (const item of session.pending) for (const id of item.linked?.unitIds ?? []) {
      const member = this.options.linkedSession?.(id)
      if (!member?.confirmed || member.state.status === 'closed') throw new OfficeServerError('SYNC_LINKED_WAIT', '请重新连接全部关联文档后共同处理冲突。', 0, true)
      owners.set(id, member)
      if (owners.size > 100) throw new OfficeServerError('RESOURCE_LIMIT', '关联冲突文档超过共同恢复预算。')
    }
    const sessions = [...owners.values()]
    if (sessions.length < 2 || !this.options.journal.writeBatch) throw new OfficeServerError('SYNC_LINKED_WAIT', '联合冲突缺少参与文档或原子日志。')
    for (const session of sessions) {
      session.current()
      if (session.recovering || session.options.journal !== this.options.journal || session.options.client !== this.options.client || session.options.userId !== this.options.userId) throw new OfficeServerError('SYNC_IDENTITY', '联合恢复所有者不一致或正在恢复。')
      if (typeof choices !== 'string' && !Object.hasOwn(choices, session.options.unitId)) throw new OfficeServerError('SYNC_LINKED_CHOICES', '合并内容缺少参与文档。')
    }
    for (const session of sessions) session.recovering = true
    try {
      await Promise.all(sessions.map(async session => { await session.work?.catch(() => undefined); await session.persistence }))
      const saved = sessions.map(session => ({ session, old: session.record(), local: session.localContent() }))
      const snapshots = await Promise.all(sessions.map(session => session.readWithViewCheck(session.options.client.snapshot(session.options.unitId, undefined, { signal: session.lifetime.signal }))))
      const candidates = saved.map(({ session, old, local }, index) => {
        session.current()
        if (!syncEquivalent(local, session.localContent())) throw new OfficeServerError('LOCAL_RECOVERY_CONFLICT', '联合恢复期间本地内容已更改。', 409)
        const source = snapshots[index]!, latest = { ...source, model: withSheetThreadSyncIdentities(source.model) }
        const choice = typeof choices === 'string' ? choices : choices[session.options.unitId]!
        const desired = choice === 'remote' ? latest.model : choice === 'local' ? local : choice
        if (desired.id !== latest.unitId || desired.kind !== latest.model.kind) throw new OfficeServerError('SYNC_IDENTITY', '联合合并内容身份无效。')
        const mutations = diffSyncModels(latest.model, desired)
        if (mutations.length) session.options.validatePending?.(latest.model, desired)
        const recovery: SyncRecovery = { recoveryId: crypto.randomUUID(), timestamp: Date.now(), confirmed: old.confirmed, pending: old.pending, local }
        return { session, old, latest, mutations, recovery }
      })
      const transactionId = crypto.randomUUID(), clientId = crypto.randomUUID(), unitIds = sessions.map(session => session.options.unitId)
      const changed = candidates.some(candidate => candidate.mutations.length)
      const request = changed ? decodeSyncLinkedRequest({ protocolVersion: 1, clientId, transactionId, participants: candidates.map(candidate => ({
        unitId: candidate.session.options.unitId, clientId: candidate.session.clientId, baseServerRevision: candidate.latest.revision,
        mutations: candidate.mutations, label: '合并关联文档同步冲突',
      })) }) : undefined
      const records = candidates.map(candidate => decodeSyncJournal(cloneSyncValue({ ...candidate.old, confirmed: candidate.latest,
        pending: changed ? [{ transactionId, mutations: candidate.mutations, label: '合并关联文档同步冲突', linked: { clientId, unitIds, request } }] : [],
        recoveries: [...(candidate.old.recoveries ?? []), candidate.recovery],
      }, 256 * 1024 * 1024)))
      await SyncUnitSession.persistLinked(sessions, records)
      for (let index = 0; index < sessions.length; index++) {
        const session = sessions[index]!, record = records[index]!
        session.current(); session.confirmed = record.confirmed; session.pending = record.pending; session.recoveries = record.recoveries ?? []
      }
      for (const session of sessions) await session.publish()
      for (const session of sessions) { session.recovering = false; session.stateChanged('syncing') }
      const outcomes = await Promise.allSettled(sessions.map(session => session.synchronize()))
      for (const session of sessions) session.watch()
      const failure = outcomes.find(outcome => outcome.status === 'rejected')
      if (failure?.status === 'rejected') throw failure.reason
    } catch (error) { for (const session of sessions) session.failed(error); throw error }
    finally { for (const session of sessions) session.recovering = false }
  }
  dispose(finalLocal?: Promise<SyncRecord | undefined>): void {
    if (this.lifetime.signal.aborted) return
    this.lifetime.abort()
    const release = this.releaseJournal; this.releaseJournal = undefined
    const writes = finalLocal ? Promise.all([finalLocal, this.work?.catch(() => undefined)]).then(async ([local]) => {
      if (local) await this.enqueueLocal(local)
      await this.persistence
    }) : this.persistence
    this.closing = writes.finally(() => release?.())
    void this.closing.catch(() => undefined)
    this.stateChanged('closed')
  }
  /** Wait for writes already accepted by this owner before closing its journal. */
  drained(): Promise<void> { return this.closing ?? this.persistence }
}
