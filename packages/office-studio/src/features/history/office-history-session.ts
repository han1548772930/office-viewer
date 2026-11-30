import type { OfficeServerClient } from '../collaboration/office-server-client'
import { OfficeServerError, syncIdentity, syncInteger, syncString, type OfficeServerJob, type SyncSnapshot } from '../collaboration/office-server-protocol'
import { decodeOfficeHistoryDifference, type OfficeHistoryDifference } from './office-history-diff'

export interface OfficeHistoryRequest { unitId: string; sourceRevision: number; fromRevision?: number; jobId?: string }
export interface OfficeHistoryProgress { stage: 'reading' | 'comparing' | 'ready'; job?: OfficeServerJob }
export interface OfficeHistoryPreview { source: SyncSnapshot; before?: SyncSnapshot; difference?: OfficeHistoryDifference }
export interface OfficeHistorySessionOptions {
  signal?: AbortSignal; current?: () => boolean; timeoutMs?: number
  onProgress?: (progress: OfficeHistoryProgress) => void
}
type HistoryClient = Pick<OfficeServerClient, 'snapshot' | 'createJob' | 'job' | 'cancelJob' | 'jobResult'>
interface Operation { unitId: string; controller: AbortController; job?: OfficeServerJob; generation: number; ownsJob: boolean; cancelRequested?: boolean }

function abortable<T>(promise: Promise<T>, signal: AbortSignal): Promise<T> {
  return new Promise((resolve, reject) => {
    const abort = () => { signal.removeEventListener('abort', abort); reject(signal.reason ?? new DOMException('历史预览已取消。', 'AbortError')) }
    signal.addEventListener('abort', abort, { once: true })
    if (signal.aborted) abort()
    promise.then(value => { signal.removeEventListener('abort', abort); resolve(value) }, reason => { signal.removeEventListener('abort', abort); reject(reason) })
  })
}
function pause(milliseconds: number, signal: AbortSignal): Promise<void> {
  return new Promise((resolve, reject) => {
    const abort = () => { clearTimeout(timer); signal.removeEventListener('abort', abort); reject(signal.reason ?? new DOMException('历史比较已取消。', 'AbortError')) }
    const timer = setTimeout(() => { signal.removeEventListener('abort', abort); resolve() }, milliseconds)
    signal.addEventListener('abort', abort, { once: true }); if (signal.aborted) abort()
  })
}

/** One owner for an open/selectVersion/close cycle. Server Rust owns the
 * difference algorithm; this service only reads, cancels and publishes DTOs. */
export class OfficeHistorySession {
  private operation?: Operation
  private generation = 0
  private disposed = false
  private readonly client: HistoryClient;
  constructor(client: HistoryClient) {
    this.client = client;
    }
  private cancelJob(operation: Operation): void {
    if (operation.ownsJob && !operation.cancelRequested && operation.job?.unitId === operation.unitId
      && ['queued', 'running'].includes(operation.job.status)) {
      operation.cancelRequested = true
      void this.client.cancelJob(operation.unitId, operation.job.jobId).catch(() => undefined)
    }
  }
  cancel(): void {
    const operation = this.operation
    this.operation = undefined; this.generation++
    if (operation) { operation.controller.abort(new DOMException('历史版本选择已更改。', 'AbortError')); this.cancelJob(operation) }
  }
  dispose(): void { if (this.disposed) return; this.disposed = true; this.cancel() }
  async open(request: OfficeHistoryRequest, options: OfficeHistorySessionOptions = {}): Promise<OfficeHistoryPreview> {
    if (this.disposed) throw new OfficeServerError('DISPOSED', '历史预览会话已释放。')
    syncIdentity(request.unitId); syncInteger(request.sourceRevision)
    if (request.fromRevision !== undefined) syncInteger(request.fromRevision)
    if (request.jobId !== undefined) { syncString(request.jobId); if (request.fromRevision === undefined) throw new TypeError('比较作业需要两个确认版本。') }
    const timeoutMs = options.timeoutMs ?? 120_000
    if (!Number.isSafeInteger(timeoutMs) || timeoutMs < 1 || timeoutMs > 2_147_483_647) throw new RangeError('历史预览的超时预算无效。')
    this.cancel()
    const operation: Operation = { unitId: request.unitId, controller: new AbortController(), generation: ++this.generation, ownsJob: request.jobId === undefined }
    this.operation = operation
    const signal = operation.controller.signal, abort = () => operation.controller.abort(options.signal?.reason)
    const timer = setTimeout(() => operation.controller.abort(new OfficeServerError('HISTORY_TIMEOUT', '历史预览超过本次时间预算，请重试。', 408, true)), timeoutMs)
    options.signal?.addEventListener('abort', abort, { once: true }); if (options.signal?.aborted) abort()
    const check = () => {
      if (signal.aborted) throw signal.reason ?? new DOMException('历史预览已取消。', 'AbortError')
      if (this.disposed || this.operation !== operation || this.generation !== operation.generation || options.current && !options.current()) {
        operation.controller.abort(new OfficeServerError('HISTORY_OWNER_CHANGED', '历史预览的文档或连接已更换。'))
        throw signal.reason
      }
    }
    const progress = (value: OfficeHistoryProgress) => { check(); options.onProgress?.(value); check() }
    try {
      progress({ stage: 'reading' })
      const [source, before] = await Promise.all([this.client.snapshot(request.unitId, request.sourceRevision, { signal }),
        request.fromRevision === undefined ? Promise.resolve(undefined) : request.fromRevision === request.sourceRevision
          ? Promise.resolve(undefined) : this.client.snapshot(request.unitId, request.fromRevision, { signal })])
      check()
      if (source.unitId !== request.unitId || source.revision !== request.sourceRevision || before && (before.unitId !== request.unitId
        || before.revision !== request.fromRevision || before.model.kind !== source.model.kind)) throw new OfficeServerError('PROTOCOL_INVALID', '历史快照的身份、产品或版本不一致。')
      let difference: OfficeHistoryDifference | undefined
      if (request.fromRevision !== undefined && request.fromRevision !== request.sourceRevision) {
        // Keep the creation request alive until its durable ID arrives. A
        // cancelled view can then retire a late queued job rather than lose it.
        const creation = request.jobId ? this.client.job(request.unitId, request.jobId, { signal })
          : this.client.createJob(request.unitId, request.sourceRevision, { kind: 'revisionDiff', fromRevision: request.fromRevision }, crypto.randomUUID())
        void creation.then(job => { if (signal.aborted || this.operation !== operation) { operation.job = job; this.cancelJob(operation) } }, () => undefined)
        operation.job = await abortable(creation, signal); check()
        let delay = 200
        for (;;) {
          const job = operation.job
          if (job.unitId !== request.unitId || job.sourceRevision !== request.sourceRevision || job.kind.kind !== 'revisionDiff'
            || job.kind.fromRevision !== request.fromRevision) throw new OfficeServerError('PROTOCOL_INVALID', '历史比较作业与所选版本不一致。')
          progress({ stage: 'comparing', job })
          if (job.status === 'succeeded') break
          if (job.status === 'cancelled') throw new DOMException('历史比较作业已取消。', 'AbortError')
          if (job.status === 'failed') throw new OfficeServerError(job.error?.code ?? 'HISTORY_COMPARE_FAILED', job.error?.message ?? '历史版本比较失败。')
          await pause(delay, signal); check()
          operation.job = await this.client.job(request.unitId, job.jobId, { signal }); check()
          delay = Math.min(1000, delay + 200)
        }
        difference = decodeOfficeHistoryDifference(await this.client.jobResult(request.unitId, operation.job.jobId, { signal }),
          { unitId: request.unitId, fromRevision: request.fromRevision, sourceRevision: request.sourceRevision }); check()
      } else if (request.fromRevision !== undefined) {
        difference = decodeOfficeHistoryDifference({ protocolVersion: 1, kind: 'revisionDiff', unitId: request.unitId,
          fromRevision: request.fromRevision, sourceRevision: request.sourceRevision, changes: [] })
      }
      progress({ stage: 'ready' })
      return { source, ...(request.fromRevision === request.sourceRevision ? { before: source } : before ? { before } : {}), ...(difference ? { difference } : {}) }
    } catch (error) { this.cancelJob(operation); throw error }
    finally {
      clearTimeout(timer); options.signal?.removeEventListener('abort', abort)
      if (this.operation === operation) this.operation = undefined
    }
  }
}
