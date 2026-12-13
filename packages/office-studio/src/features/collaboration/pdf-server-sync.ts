import type { Disposable } from '../../api/events.ts'
import type { FPdf, PdfSnapshot } from '../../api/pdf-facade.ts'
import type { OfficeServerRequestOptions } from './office-server-client.ts'
import { decodeOfficeServerPolicy, OfficeServerError, syncIdentity, syncRecord, type OfficeServerPolicy, type SyncRecord, type SyncRequest, type SyncSnapshot, type SyncValue } from './office-server-protocol.ts'
import { officePdfMedia, type OfficePdfResourceCache, type OfficeServerPdfTransport } from './pdf-server-document.ts'
import type { SyncJournal } from './sync-journal.ts'
import { applySyncMutations, syncEquivalent } from './sync-mutations.ts'
import { SyncUnitSession, type SyncConnectionState } from './sync-unit-session.ts'

export interface OfficeServerPdfConnectOptions {
  journal: SyncJournal
  userId: string
  assertCurrent(): void
  readSnapshot(): PdfSnapshot
  applySnapshot(snapshot: PdfSnapshot, localRevision: number, signal?: AbortSignal, sameSource?: boolean): Promise<boolean>
  onState?: (state: SyncConnectionState) => void
  onEvents?: (events: readonly SyncValue[], resyncRequired: boolean) => void
  onPolicy?: (policy: OfficeServerPolicy) => void
  onViewRejected?: () => void
  signal?: AbortSignal
  confirmedInitial?: SyncSnapshot
  offlineInitial?: OfficeServerOfflinePdf
}

export interface OfficeServerOfflinePdf {
  readonly userId: string
  readonly policy: OfficeServerPolicy
  readonly confirmed: SyncSnapshot
  readonly snapshot: PdfSnapshot
}

interface CapturedPdfRevision {
  snapshot: PdfSnapshot
  revision: number
}
type PdfSyncUnit = Pick<FPdf, 'getId' | 'getRevision' | 'subscribe'>

const offlineOrigins = new WeakMap<OfficeServerOfflinePdf, { server: string; proof: string; access: string }>()
const accessKey = 'pdf-verified-access-v1'

export function isPdfOfflineTransportFailure(error: unknown): boolean {
  return error instanceof OfficeServerError && error.status === 0 && error.retryable
    && (error.code === 'NETWORK_ERROR' || error.code === 'REQUEST_TIMEOUT')
}

function internalPolicy(policy: OfficeServerPolicy, unitId: string): boolean {
  return policy.unitId === unitId && policy.capabilities.view && policy.actionCeiling === undefined && policy.validUntil === undefined
}

function accessDenied(error: unknown): error is OfficeServerError {
  return error instanceof OfficeServerError && (error.status === 401 || error.status === 403)
}

async function readAccess(journal: SyncJournal, server: string, proof: string, unitId: string): Promise<string> {
  const stored = await journal.readResource?.(server, proof, unitId, accessKey)
  if (!stored) throw new OfficeServerError('OFFLINE_UNAVAILABLE', '当前身份没有经过验证的 PDF 离线记录。')
  const access = await stored.text()
  if (access === 'null') throw new OfficeServerError('PERMISSION_DENIED', '该 PDF 的离线授权已撤销。', 403)
  return access
}

export async function invalidateOfflineOfficeServerPdf(unitId: string, transport: OfficeServerPdfTransport, journal: SyncJournal,
  options: OfficeServerRequestOptions = {}): Promise<void> {
  if (!journal.writeResource) return
  const proof = await transport.client.pdfOfflineCredentialFingerprint(options)
  await journal.writeResource(transport.client.baseUrl, proof, unitId, accessKey, new Blob(['null']))
}

export async function readOfflineOfficeServerPdf(unitId: string, transport: OfficeServerPdfTransport, journal: SyncJournal,
  options: OfficeServerRequestOptions = {}): Promise<OfficeServerOfflinePdf> {
  const { client } = transport, server = client.baseUrl
  if (!journal.readResource) throw new OfficeServerError('OFFLINE_UNAVAILABLE', '没有可读取的 PDF 离线资源日志。')
  const proof = await client.pdfOfflineCredentialFingerprint(options)
  const accessText = await readAccess(journal, server, proof, unitId)
  let access: unknown
  try { access = JSON.parse(accessText) }
  catch { throw new OfficeServerError('OFFLINE_INVALID', 'PDF 离线访问记录无法读取。') }
  syncRecord(access, 'PDF 离线访问记录')
  if (access.version !== 1) throw new OfficeServerError('OFFLINE_INVALID', 'PDF 离线访问记录版本无效。')
  const userId = syncIdentity(access.userId), policy = decodeOfficeServerPolicy(access.policy)
  if (!internalPolicy(policy, unitId)) throw new OfficeServerError('PERMISSION_DENIED', '当前 PDF 策略不允许恢复离线访问。', 403)
  const record = await journal.read(server, userId, unitId)
  if (!record || record.server !== server || record.userId !== userId || record.unitId !== unitId) {
    throw new OfficeServerError('OFFLINE_UNAVAILABLE', '当前身份没有 PDF 确认快照。')
  }
  const confirmed = record.confirmed
  const snapshot = await transport.hydrate(confirmed, options, {
    read: reference => journal.readResource!(server, userId, unitId, reference.mediaId),
    write: async () => {},
  }, true)
  if (await readAccess(journal, server, proof, unitId) !== accessText) {
    throw new OfficeServerError('OFFLINE_CHANGED', 'PDF 离线授权已更新，请重新打开。')
  }
  options.signal?.throwIfAborted()
  const initial = Object.freeze({ userId, policy, confirmed, snapshot })
  offlineOrigins.set(initial, { server, proof, access: accessText })
  return initial
}

function replaced(): OfficeServerError {
  return new OfficeServerError('LOCAL_RECOVERY_CONFLICT', '同步期间 PDF 内容已变化。两份内容仍保留，可在同步会话中处理冲突。', 409)
}

/** Uses the same confirmed revisions, rebase and outbox as other Office units. */
export class OfficeServerPdfSession implements Disposable {
  private readonly pdf: PdfSyncUnit
  private readonly transport: OfficeServerPdfTransport
  private readonly options: OfficeServerPdfConnectOptions
  private readonly lifetime = new AbortController()
  private subscription?: Disposable
  private readonly session: SyncUnitSession
  private readonly cached = new Set<string>()
  private readonly resourceCache: OfficePdfResourceCache
  private readonly temporary = new Map<string, Blob>()
  private readonly unitId: string
  private model?: SyncRecord
  private serializedRevision = -1
  private capturedRevision = -1
  private pendingLocal = Promise.resolve()
  private latestCapture?: CapturedPdfRevision
  private localFailure?: OfficeServerError
  private applying = false
  private policyGeneration = -1
  private proof?: string
  private accessWrites = Promise.resolve()
  private rejection?: Promise<void>
  private rejectionReason?: OfficeServerError
  private allowOffline = false
  private offline = false
  private readonly abort = () => this.dispose()

  constructor(pdf: PdfSyncUnit, transport: OfficeServerPdfTransport, options: OfficeServerPdfConnectOptions) {
    this.pdf = pdf
    this.transport = transport
    this.options = options
    this.unitId = pdf.getId()
    const server = transport.client.baseUrl, { journal, userId } = options
    this.resourceCache = {
      read: async reference => this.temporary.get(reference.mediaId)
        ?? await journal.readResource?.(server, userId, this.unitId, reference.mediaId),
      write: async (reference, blob) => {
        if (reference.unitId !== this.unitId || blob.size !== reference.size) throw new OfficeServerError('OFFLINE_INVALID', '离线 PDF 的资源与文档身份不符。')
        if (this.cached.has(reference.mediaId)) return
        if (journal.writeResource) await journal.writeResource(server, userId, this.unitId, reference.mediaId, blob)
        else this.temporary.set(reference.mediaId, blob)
        this.cached.add(reference.mediaId)
      },
    }
    this.session = new SyncUnitSession({
      client: transport.client, journal, userId, unitId: this.unitId,
      host: {
        read: () => {
          if (!this.model) throw new OfficeServerError('SYNC_NOT_READY', 'PDF 尚未读取确认内容。')
          return this.model
        },
        assertCurrent: () => this.current(),
        publish: model => this.publish(model),
      },
      beforeSubmit: (request, signal, confirmed) => this.stageResources(request, signal, confirmed),
      beforeSynchronize: async () => {
        if (this.offline) { await this.identify(); await this.refreshPolicy(); this.offline = false }
      },
      beforeReceive: () => this.finishLocalEdits(),
      onState: state => {
        if (state.status === 'offline') this.offline = true
        this.options.onState?.(this.state)
      },
      onPolicyGeneration: async generation => { if (generation > this.policyGeneration) await this.refreshPolicy() },
      onEvents: options.onEvents,
      onViewRejected: reason => this.viewRejected(reason),
      onWriteForbidden: () => this.recheckReadAfterWriteDenial(),
    })
    this.options.signal?.addEventListener('abort', this.abort, { once: true })
    if (this.options.signal?.aborted) this.dispose()
  }

  get state(): SyncConnectionState {
    const state = this.session.state
    if (state.status === 'closed') return state
    if (this.localFailure) return { ...state, status: 'error', durable: false, error: this.localFailure }
    if (this.latestCapture) return { ...state, status: state.status === 'ready' ? 'syncing' : state.status, durable: false }
    if (this.temporary.size && !this.options.journal.writeResource) return { ...state, durable: false }
    return state
  }

  private current(): void {
    this.lifetime.signal.throwIfAborted()
    if (this.rejection) throw this.rejectionReason ?? new OfficeServerError('PERMISSION_DENIED', '当前身份无权读取此 PDF。', 403)
    this.options.assertCurrent()
  }

  private recordAccess(policy?: OfficeServerPolicy): Promise<void> {
    const proof = this.proof, { journal } = this.options
    if (!proof || !journal.writeResource) return Promise.resolve()
    const data = policy && this.allowOffline && internalPolicy(policy, this.unitId) ? { version: 1, userId: this.options.userId, policy } : null
    const write = this.accessWrites.then(() => journal.writeResource!(this.transport.client.baseUrl, proof, this.unitId, accessKey,
      new Blob([JSON.stringify(data)], { type: 'application/json' })))
    this.accessWrites = write.catch(() => undefined)
    return write
  }

  private viewRejected(reason?: OfficeServerError): Promise<void> {
    if (this.rejection) return this.rejection
    this.rejectionReason = reason
    this.allowOffline = false
    this.rejection = (async () => {
      try {
        if (this.proof) await this.recordAccess()
        else await invalidateOfflineOfficeServerPdf(this.unitId, this.transport, this.options.journal, { signal: this.lifetime.signal })
      } catch (error) {
        if (!accessDenied(error)) this.localError(error)
      }
      this.options.onViewRejected?.()
    })()
    return this.rejection
  }

  private async withReadAccess<T>(request: Promise<T>): Promise<T> {
    try { return await request }
    catch (reason) {
      if (accessDenied(reason)) await this.viewRejected(reason)
      throw reason
    }
  }

  private async recheckReadAfterWriteDenial(): Promise<void> {
    // A denied change can also mean View was removed after the last pull.
    // Resume cached access only after fetching the current author policy.
    try { await this.recordAccess() }
    catch (error) { this.localError(error) }
    try { await this.refreshPolicy() }
    catch (error) {
      if (isPdfOfflineTransportFailure(error)) this.offline = true
      else if (!accessDenied(error)) this.localError(error)
    }
  }

  private async identify(): Promise<void> {
    const signal = this.lifetime.signal
    const identity = await this.withReadAccess(this.transport.client.identity({ signal }))
    const journal = this.options.journal
    if (journal.writeResource && journal.readResource) {
      this.proof = await this.withReadAccess(this.transport.client.pdfOfflineCredentialFingerprint({ signal }))
    }
    this.current()
    if (identity.userId !== this.options.userId) {
      await this.viewRejected()
      throw new OfficeServerError('AUTH_CHANGED', '本地身份与 PDF 协作身份不同。', 401)
    }
    this.allowOffline = !identity.externalAccess
  }

  private async refreshPolicy(): Promise<void> {
    const policy = await this.withReadAccess(this.transport.client.permissions(this.unitId, { signal: this.lifetime.signal }))
    this.current()
    if (policy.unitId !== this.unitId || policy.generation < this.policyGeneration) throw new OfficeServerError('PROTOCOL_INVALID', '同步 PDF 的权限版本无效。')
    this.policyGeneration = policy.generation
    if (!policy.capabilities.view || (policy.validUntil ?? Infinity) <= Date.now()) {
      await this.viewRejected()
      throw new OfficeServerError('PERMISSION_DENIED', '当前身份无权读取此 PDF。', 403)
    }
    this.options.onPolicy?.(policy)
    await this.recordAccess(policy)
  }

  async open(): Promise<void> {
    this.current()
    const signal = this.lifetime.signal
    const initial = this.options.offlineInitial
    let confirmed: SyncSnapshot
    if (initial) {
      const origin = offlineOrigins.get(initial)
      const proof = await this.transport.client.pdfOfflineCredentialFingerprint({ signal })
      if (!origin || origin.server !== this.transport.client.baseUrl || origin.proof !== proof || !internalPolicy(initial.policy, this.unitId)
        || initial.userId !== this.options.userId || initial.confirmed.unitId !== this.unitId) {
        throw new OfficeServerError('AUTH_CHANGED', 'PDF 离线授权属于另一身份或文档。', 401)
      }
      if (await readAccess(this.options.journal, origin.server, proof, this.unitId) !== origin.access) {
        throw new OfficeServerError('OFFLINE_CHANGED', 'PDF 离线授权已更新，请重新打开。')
      }
      this.proof = proof
      this.offline = true
      this.policyGeneration = initial.policy.generation
      this.options.onPolicy?.(initial.policy)
      confirmed = initial.confirmed
    } else {
      await this.identify()
      await this.refreshPolicy()
      confirmed = this.options.confirmedInitial ?? await this.withReadAccess(this.transport.client.snapshot(this.unitId, undefined, { signal }))
    }
    this.current()
    if (confirmed.unitId !== this.unitId) throw new OfficeServerError('PROTOCOL_INVALID', '确认的 PDF 文档身份无效。')
    officePdfMedia(confirmed)
    const expected = this.pdf.getRevision()
    this.model = await this.transport.encodeLocal(this.options.readSnapshot(), this.resourceCache, signal)
    this.current()
    if (expected !== this.pdf.getRevision()) throw replaced()
    this.serializedRevision = this.capturedRevision = expected
    this.subscription = this.pdf.subscribe(() => this.captureLocal())
    await this.session.open(confirmed)
    this.current()
  }

  private captureLocal(): void {
    if (this.applying || this.lifetime.signal.aborted) return
    try {
      this.current()
      const revision = this.pdf.getRevision()
      if (revision === this.capturedRevision) return
      const capture = { snapshot: this.options.readSnapshot(), revision }
      this.latestCapture = capture
      this.capturedRevision = revision
      this.pendingLocal = this.pendingLocal.then(() => this.encodeCapture(capture)).catch(error => {
        if (this.latestCapture === capture) this.capturedRevision = this.serializedRevision
        this.localError(error)
      })
      this.options.onState?.(this.state)
    } catch (error) { this.localError(error) }
  }

  private async encodeCapture(capture: CapturedPdfRevision): Promise<void> {
    // Accepted snapshots retain their own source and image blobs across unit closure.
    this.model = await this.transport.encodeLocal(capture.snapshot, this.resourceCache)
    this.serializedRevision = capture.revision
    if (this.latestCapture === capture) this.latestCapture = undefined
    this.localFailure = undefined
    if (!this.lifetime.signal.aborted) {
      this.session.observe()
      this.options.onState?.(this.state)
    }
  }

  private localError(error: unknown): void {
    this.localFailure = error instanceof OfficeServerError ? error
      : new OfficeServerError('OFFLINE_WRITE_FAILED', error instanceof Error ? error.message : '无法保留本地 PDF 编辑。')
    if (!this.lifetime.signal.aborted) this.options.onState?.(this.state)
  }

  private async publish(model: SyncRecord): Promise<void> {
    this.current()
    const expected = this.pdf.getRevision()
    if (expected !== this.serializedRevision) throw replaced()
    const envelope: SyncSnapshot = { protocolVersion: 1, model, unitId: this.unitId,
      revision: this.session.state.serverRevision, timestamp: 0 }
    const snapshot = await this.withReadAccess(this.transport.hydrate(envelope, { signal: this.lifetime.signal }, this.resourceCache, this.offline))
    this.current()
    if (expected !== this.pdf.getRevision()) throw replaced()
    this.applying = true
    let applied = false
    try {
      const sameSource = syncEquivalent(this.model?.source, model.source)
      applied = await this.options.applySnapshot(snapshot, expected, this.lifetime.signal, sameSource)
      this.current()
      if (!applied) throw replaced()
      this.model = model
      this.serializedRevision = this.capturedRevision = this.pdf.getRevision()
    } finally {
      this.applying = false
      if (!applied) this.captureLocal()
    }
  }

  private async stageResources(request: SyncRequest, signal: AbortSignal, current: SyncSnapshot): Promise<void> {
    const base = request.baseServerRevision === current.revision ? current
      : await this.withReadAccess(this.transport.client.snapshot(this.unitId, request.baseServerRevision, { signal }))
    this.current()
    if (base.unitId !== this.unitId || base.revision !== request.baseServerRevision) {
      throw new OfficeServerError('PROTOCOL_INVALID', '待确认 PDF 的原始基准无效。')
    }
    const confirmedMedia = new Set(officePdfMedia(base).map(({ reference }) => reference.mediaId))
    const candidate = { ...base, model: applySyncMutations(base.model, request.mutations) }
    for (const { reference, mimeType } of officePdfMedia(candidate)) {
      if (confirmedMedia.has(reference.mediaId)) continue
      const blob = await this.resourceCache.read(reference, mimeType)
      this.current()
      if (!blob) throw new OfficeServerError('OFFLINE_RESOURCE_MISSING', '待确认 PDF 的离线资源缺失。')
      const extension = mimeType === 'application/pdf' ? 'pdf' : mimeType.split('/')[1]!
      await this.transport.client.stagePdfMedia(new File([blob], `resource.${extension}`, { type: mimeType }), reference, { signal })
      confirmedMedia.add(reference.mediaId)
    }
  }

  private async finishLocalEdits(): Promise<void> {
    let pending: Promise<void>
    do { pending = this.pendingLocal; await pending } while (pending !== this.pendingLocal)
    if (this.localFailure) throw this.localFailure
  }

  async flush(): Promise<void> {
    this.current()
    this.captureLocal()
    await this.finishLocalEdits()
    if (this.session.state.status === 'error') await this.session.retry()
    else await this.session.flush()
  }

  /** Pin the server version only after the editor capture and submission queues drain. */
  async confirmExportRevision(signal?: AbortSignal): Promise<number> {
    const wait = signal ? AbortSignal.any([this.lifetime.signal, signal]) : this.lifetime.signal
    wait.throwIfAborted()
    // Cancel only the download wait. The outbox belongs to the editor.
    let cancel!: () => void
    const canceled = new Promise<never>((_, reject) => {
      cancel = () => reject(wait.reason)
      wait.addEventListener('abort', cancel, { once: true })
    })
    try { await Promise.race([this.flush(), canceled]) }
    finally { wait.removeEventListener('abort', cancel) }
    wait.throwIfAborted()
    this.current()
    const state = this.state
    if (state.status !== 'ready' || state.pendingCount || !state.durable) {
      throw state.error ?? new OfficeServerError('SYNC_BLOCKED', '当前 PDF 更改尚未在服务器确认。')
    }
    return state.serverRevision
  }

  async retry(): Promise<void> {
    this.current()
    this.captureLocal()
    await this.finishLocalEdits()
    await this.session.retry()
  }

  async resolveConflict(choice: 'local' | 'remote' | SyncRecord): Promise<void> {
    this.current()
    this.captureLocal()
    await this.finishLocalEdits()
    await this.session.resolveConflict(choice)
  }

  async drained(): Promise<void> {
    await this.pendingLocal
    await Promise.all([this.accessWrites, this.session.drained()])
    if (this.localFailure) throw this.localFailure
  }

  dispose(): void {
    if (this.lifetime.signal.aborted) return
    this.lifetime.abort()
    this.options.signal?.removeEventListener('abort', this.abort)
    this.subscription?.dispose()
    this.subscription = undefined
    const finalModel = this.pendingLocal.then(async () => {
      if (this.latestCapture) await this.encodeCapture(this.latestCapture)
      return this.model
    })
    this.session.dispose(finalModel)
    void this.session.drained().finally(() => this.temporary.clear()).catch(() => undefined)
  }
}

export async function connectOfficeServerPdf(pdf: PdfSyncUnit, transport: OfficeServerPdfTransport, options: OfficeServerPdfConnectOptions): Promise<OfficeServerPdfSession> {
  const session = new OfficeServerPdfSession(pdf, transport, options)
  try { await session.open(); return session }
  catch (error) { session.dispose(); throw error }
}
