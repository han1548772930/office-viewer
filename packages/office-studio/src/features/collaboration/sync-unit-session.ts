import { OfficeServerClient } from './office-server-client'
import { cloneSyncValue, decodeSyncMutation, OfficeServerError, syncRecord, type SyncChangeset, type SyncMutation, type SyncRecord, type SyncSnapshot, type SyncValue } from './office-server-protocol'
import { applySyncMutations, diffSyncModels, prepareSyncTransaction, rebaseSyncMutations, syncEquivalent } from './sync-mutations'
import { withSheetThreadSyncIdentities } from './sync-content-model'
import { rebaseLiteralSheetCells } from './sync-sheet-cells'
import { decodeSyncJournal, type SyncJournal, type SyncJournalRecord, type SyncPendingChange, type SyncRecovery } from './sync-journal'

export type SyncConnectionStatus = 'connecting' | 'ready' | 'syncing' | 'offline' | 'conflict' | 'error' | 'closed'
export interface SyncConnectionState { status: SyncConnectionStatus; unitId: string; serverRevision: number; pendingCount: number; durable: boolean; error?: OfficeServerError }
export interface SyncUnitHost { read(): SyncRecord; publish(model: SyncRecord): void; assertCurrent(): void; markSaved?(): void }
export interface SyncUnitSessionOptions {
  client: OfficeServerClient; journal: SyncJournal; userId: string; unitId: string; host: SyncUnitHost
  onState?: (state: SyncConnectionState) => void
  onEvents?: (events: readonly SyncValue[], resyncRequired: boolean) => void
  onPolicyGeneration?: (generation: number) => void | Promise<void>
  onViewRejected?: () => void
  beforeSynchronize?: () => Promise<void>
  validatePending?: (before: SyncRecord, after: SyncRecord) => void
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
  private confirmed?: SyncSnapshot
  private pending: SyncPendingChange[] = []
  private recoveries: SyncRecovery[] = []
  private displayed?: SyncRecord
  private clientId: string = crypto.randomUUID()
  private readonly lifetime = new AbortController()
  private releaseJournal?: () => void
  private persistence: Promise<void> = Promise.resolve()
  private work?: Promise<void>
  private watching = false
  private publishing = false
  private dirtyVersion = 0
  private durableVersion = 0
  private stateValue: SyncConnectionState
  private readonly options: SyncUnitSessionOptions;
  constructor(options: SyncUnitSessionOptions) {
    this.options = options;
     this.stateValue = { status: 'connecting', unitId: options.unitId, serverRevision: 0, pendingCount: 0, durable: false } }
  get state(): SyncConnectionState { return { ...this.stateValue } }
  get blocked(): boolean { return ['conflict', 'error', 'closed'].includes(this.stateValue.status) }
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
    const version = ++this.dirtyVersion
    const task = this.persistence.then(() => this.options.journal.write(value)).then(() => { this.durableVersion = version })
    // Keep every failure observable to the caller and prevent a rejected promise
    // from disabling later explicit recovery writes.
    this.persistence = task.catch(error => { this.stateChanged('error', serverError(error)) })
    return task
  }
  private localContent(): SyncRecord { return withSheetThreadSyncIdentities(this.options.host.read()) }
  private optimistic(): SyncRecord {
    let model = this.confirmed!.model
    for (const item of this.pending) model = withSheetThreadSyncIdentities(applySyncMutations(model, item.mutations))
    return model
  }
  private publish(): void {
    this.current()
    const model = this.optimistic()
    if (this.displayed && syncEquivalent(this.displayed, model)) return
    this.publishing = true
    try {
      this.options.host.publish(model)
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
    finally { this.publishing = false }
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
      this.publish()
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
    if (this.publishing || !this.confirmed || !this.displayed || this.lifetime.signal.aborted) return
    try {
      this.current()
      const local = this.localContent(), mutations = diffSyncModels(this.displayed, local)
      if (!mutations.length) return
      if (this.pending.length >= 10_000) throw new OfficeServerError('RESOURCE_LIMIT', '离线编辑队列超过预算，当前内容仍保留在工作台。')
      this.pending.push({ transactionId: crypto.randomUUID(), mutations, ...(label ? { label } : {}) }); this.displayed = local
      if (!this.blocked) this.stateChanged('syncing')
      void this.persist().then(() => this.synchronize()).catch(error => this.failed(error))
    } catch (error) { this.failed(error) }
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
      if (acknowledged !== 0 || !nextPending[0]!.request) throw new OfficeServerError('ACK_IDENTITY', '服务端确认了未发送或乱序的本地事务。', 409)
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
    this.pending = nextPending.filter(item => item.request || item.mutations.length)
  }
  private async readWithViewCheck<T>(request: Promise<T>): Promise<T> {
    try { return await request }
    catch (error) {
      if (!this.lifetime.signal.aborted && error instanceof OfficeServerError && (error.status === 401 || error.status === 403)) {
        this.options.onViewRejected?.()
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
      this.observe()
      const previous = { confirmed: this.confirmed, pending: this.pending }
      try { for (const changeset of page.changesets) this.accept(changeset) }
      catch (error) { this.confirmed = previous.confirmed; this.pending = previous.pending; throw error }
      if (page.changesets.length) { await this.persist(); this.publish() }
      if (!page.hasMore) { if (this.confirmed!.revision !== page.revision) throw new OfficeServerError('REVISION_GAP', '服务端增量未覆盖声明的当前版本。'); return }
      if (++pages > 10_000) throw new OfficeServerError('RESOURCE_LIMIT', '缺失增量超过恢复预算。')
    }
  }
  synchronize(): Promise<void> {
    if (this.work) return this.work
    if (this.blocked || !this.confirmed) return Promise.reject(this.stateValue.error ?? new OfficeServerError('SYNC_NOT_READY', '文档同步当前不可执行。'))
    this.work = (async () => {
      this.current(); await this.persistence
      if (this.blocked) throw this.stateValue.error ?? new OfficeServerError('SYNC_BLOCKED', '同步被阻止。')
      await this.options.beforeSynchronize?.(); this.current()
      await this.pull()
      while (this.pending.length) {
        this.current()
        if (this.blocked) throw this.stateValue.error ?? new OfficeServerError('SYNC_BLOCKED', '同步被阻止。')
        const first = this.pending[0]!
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
        const acknowledgement = await this.options.client.submit(this.options.unitId, first.request, { signal: this.lifetime.signal })
        this.current()
        if (acknowledgement.clientId !== first.request.clientId || acknowledgement.transactionId !== first.transactionId || acknowledgement.userId !== this.options.userId) throw new OfficeServerError('ACK_IDENTITY', '事务确认身份不匹配。', 409)
        if (acknowledgement.serverRevision === this.confirmed!.revision + 1) { this.accept(acknowledgement); await this.persist(); this.publish() }
        else await this.pull()
        if (this.pending[0]?.transactionId === first.transactionId) throw new OfficeServerError('ACK_MISSING', '已接收的确认未出现在持久增量日志中。', 409)
      }
      await this.persist()
      if (!this.pending.length) { this.options.host.markSaved?.(); this.stateChanged('ready') }
    })().catch(error => { this.failed(error); throw error }).finally(() => {
      this.work = undefined
      if (this.pending.length && this.stateValue.status === 'syncing' && !this.lifetime.signal.aborted) queueMicrotask(() => { void this.synchronize().catch(error => this.failed(error)) })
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
    this.stateChanged('syncing'); await this.persist(); this.publish(); await this.synchronize(); this.watch()
  }
  async flush(): Promise<void> { this.current(); this.observe(); await this.persist(); await this.synchronize() }
  recoverySnapshot(): SyncJournalRecord & { local: SyncRecord } { return { ...this.record(), local: this.localContent() } }
  /** The caller explicitly chooses a merged author. Old immutable requests and
   * local content are archived durably before changing either the live author
   * or the active queue. Server history is advanced by a new transaction. */
  async resolveConflict(choice: 'remote' | 'local' | SyncRecord): Promise<void> {
    this.current()
    if (this.stateValue.status !== 'conflict' && this.stateValue.status !== 'error') throw new OfficeServerError('SYNC_NOT_CONFLICTED', '当前没有需要合并的同步冲突。')
    if (this.work) await this.work.catch(() => undefined)
    await this.persistence
    const local = this.localContent(), old = this.record(), source = await this.options.client.snapshot(this.options.unitId, undefined, { signal: this.lifetime.signal })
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
    this.publish(); this.stateChanged('syncing')
    await this.synchronize(); this.watch()
  }
  dispose(): void {
    if (this.lifetime.signal.aborted) return
    this.lifetime.abort()
    const release = this.releaseJournal; this.releaseJournal = undefined
    void this.persistence.then(() => release?.(), () => release?.())
    this.stateChanged('closed')
  }
  /** Wait for writes already accepted by this owner before closing its journal. */
  drained(): Promise<void> { return this.persistence }
}
