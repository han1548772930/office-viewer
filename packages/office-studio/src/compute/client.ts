import { isGoalSeekAction, type GoalSeekAction } from './goal-seek-protocol.ts'
import { ComputeError, isErrorData, normalizeComputeError } from './errors.ts'
import { progressUnits, readProgress, readResult } from './guards.ts'
import { COMPUTE_LIMITS, COMPUTE_PROTOCOL_VERSION, isRecord } from './protocol.ts'
import type { ComputeContext, ComputeProgress, ComputeResult, ComputeTask } from './protocol.ts'
import { cloneTask, estimateTaskMemory, taskViews, transferTaskBuffers, validateTask } from './tasks.ts'
import { createWasmTaskControl, matchesWasmTaskControl } from '../platform/wasm/task-protocol.ts'
import type { WasmTaskControl } from '../platform/wasm/task-protocol.ts'
import type { FormulaCustomCallPacket, FormulaCustomResultPacket } from './formula-custom-protocol.ts'
import { customResultViews } from './formula-custom-codec.ts'
import { readFormulaValueBuffer } from './formula-value-buffer.ts'

export type ComputeWorkerPort = Pick<Worker, 'postMessage' | 'terminate' | 'onmessage' | 'onerror'> & Partial<Pick<Worker, 'onmessageerror'>>
// A factory must not give two clients the same live Worker/event owner.
const activeWorkerOwners = new WeakSet<object>()
export interface ComputeClientOptions {
  workerFactory?: () => ComputeWorkerPort
  wasmModuleUrl?: string
  /** Includes queued inputs, active inputs, WASM copies and result allocation. */
  memoryBudgetBytes?: number
  maxPendingTasks?: number
  /** Kill/recreate a nonresponsive Worker after cooperative cancellation. */
  cancellationGraceMs?: number
  initializationTimeoutMs?: number
}
export interface SubmitComputeOptions {
  documentId: string; modelRevision: number
  /** transfer detaches complete, exclusive caller buffers during submit. */
  ownership: 'copy' | 'transfer'
  /** Interactive work runs before queued background jobs; active work finishes. */
  priority?: 'interactive' | 'background'
  signal?: AbortSignal
  timeoutMs?: number
  /** A task may lower the shared client budget; it cannot raise it. */
  memoryBudgetBytes?: number
  onProgress?: (progress: ComputeProgress) => void
  onFormulaFunction?: (call: FormulaCustomCallPacket, context: ComputeContext & { signal: AbortSignal }) => Promise<FormulaCustomResultPacket>
}
export interface ComputeJob { requestId: string; promise: Promise<ComputeResult>; cancel(): void; controlGoalSeek?(action: GoalSeekAction): boolean; controlSolver?(action: GoalSeekAction): boolean }
interface PendingJob extends ComputeContext {
  control: WasmTaskControl
  task: ComputeTask; options: SubmitComputeOptions
  memory: ReturnType<typeof estimateTaskMemory>
  inputLength: number; progressUnits: ReturnType<typeof progressUnits>
  submittedAt: number; dispatchedAt?: number
  resolve(value: ComputeResult): void; reject(error: ComputeError): void
  settled: boolean; deadline?: ReturnType<typeof setTimeout>
  removeAbort?: () => void
  functionController: AbortController
  functionCalls: Set<number>
  goalSeekAction?: GoalSeekAction
  solverAction?: GoalSeekAction
}

function validDuration(value: number): boolean { return Number.isFinite(value) && value > 0 && value <= 2_147_483_647 }

/** One bounded calculation at a time. Feature commands must recheck the returned
 * document revision immediately before applying a result as one mutation. */
export class OfficeComputeClient {
  get memoryBudgetBytes(): number { return this.memoryBudget }
  /** Captured by host-side encoding/decoding that precedes or follows a job. */
  get workerFactoryGeneration(): number { return this.factoryGeneration }
  private readonly options: ComputeClientOptions
  private readonly memoryBudget: number
  private readonly maxPending: number
  private worker: ComputeWorkerPort | null = null
  private workerFactory: ComputeClientOptions['workerFactory']
  private workerEpoch = 0
  private factoryGeneration = 0
  private startingWorker = false
  private invalidatedThroughRequest = 0
  private ready = false
  private disposed = false
  private sequence = 0
  private queue: PendingJob[] = []
  private active: PendingJob | null = null
  private revisions = new Map<string, number>()
  private documentInvalidatedThroughRequest = new Map<string, number>()
  private forgettingDocuments = new Set<string>()
  private initTimer?: ReturnType<typeof setTimeout>
  private cancellationTimer?: ReturnType<typeof setTimeout>

  constructor(options: ComputeClientOptions = {}) {
    this.options = { ...options }
    this.workerFactory = options.workerFactory
    this.memoryBudget = options.memoryBudgetBytes ?? COMPUTE_LIMITS.defaultMemoryBudget
    this.maxPending = options.maxPendingTasks ?? COMPUTE_LIMITS.maxPendingTasks
    if (!Number.isSafeInteger(this.memoryBudget) || this.memoryBudget <= 0 || this.memoryBudget > 0xffff_ffff
      || !Number.isSafeInteger(this.maxPending) || this.maxPending <= 0
      || options.workerFactory !== undefined && typeof options.workerFactory !== 'function'
      || !validDuration(options.initializationTimeoutMs ?? 15_000) || !validDuration(options.cancellationGraceMs ?? 250)) {
      throw new ComputeError('COMPUTE_INVALID_INPUT', '计算服务内存、队列及超时配置不合法')
    }
  }

  /** Revoke the previous Worker owner without replacing this client's revision,
   * budget or queue contract. Future submissions use the new factory; even a
   * previously fulfilled result must pass isCurrent with its requestId again. */
  replaceWorkerFactory(factory?: ComputeClientOptions['workerFactory']): void {
    if (this.disposed) throw new ComputeError('COMPUTE_DISPOSED', '计算服务已释放')
    if (factory !== undefined && typeof factory !== 'function') throw new ComputeError('COMPUTE_INVALID_INPUT', '计算 Worker 工厂必须是函数')
    this.workerFactory = factory
    this.factoryGeneration++
    this.invalidatedThroughRequest = this.sequence
    this.failWorker(new ComputeError('COMPUTE_STALE_RESULT', '计算 Worker 服务已替换或卸载'))
  }

  setDocumentRevision(documentId: string, modelRevision: number): void {
    this.validateContext(documentId, modelRevision)
    if (this.disposed) throw new ComputeError('COMPUTE_DISPOSED', '计算服务已释放')
    if (this.forgettingDocuments.has(documentId)) throw new ComputeError('COMPUTE_STALE_RESULT', '文档计算正在关闭')
    const previous = this.revisions.get(documentId)
    if (previous !== undefined && modelRevision < previous) throw new ComputeError('COMPUTE_INVALID_INPUT', '文档版本不能倒退')
    this.revisions.set(documentId, modelRevision)
    for (const job of [...this.queue, ...(this.active ? [this.active] : [])]) {
      if (job.documentId === documentId && job.modelRevision !== modelRevision) {
        this.cancelJob(job.requestId, new ComputeError('COMPUTE_STALE_RESULT', '模型已更新，旧计算任务已失效'))
      }
    }
  }

  isCurrent(context: Pick<ComputeContext, 'documentId' | 'modelRevision'> & { requestId?: string }): boolean {
    if (this.disposed || this.forgettingDocuments.has(context.documentId) || this.revisions.get(context.documentId) !== context.modelRevision) return false
    if (context.requestId === undefined) return true
    const match = /^compute-(\d+)$/u.exec(context.requestId), sequence = match && Number(match[1])
    const invalidatedThrough = Math.max(this.invalidatedThroughRequest, this.documentInvalidatedThroughRequest.get(context.documentId) ?? 0)
    return typeof sequence === 'number' && Number.isSafeInteger(sequence) && sequence > invalidatedThrough && sequence <= this.sequence
  }

  forgetDocument(documentId: string): void {
    if (this.disposed || this.forgettingDocuments.has(documentId)) return
    // Close the gate before cancellation callbacks can submit the same unit.
    // Keep its request floor when the same ID/revision is opened again.
    this.forgettingDocuments.add(documentId)
    this.documentInvalidatedThroughRequest.set(documentId, this.sequence)
    this.revisions.delete(documentId)
    try {
      for (const job of [...this.queue, ...(this.active ? [this.active] : [])]) {
        if (job.documentId === documentId) this.cancelJob(job.requestId, new ComputeError('COMPUTE_STALE_RESULT', '文档已关闭'))
      }
    } finally { this.forgettingDocuments.delete(documentId) }
  }

  submit(task: ComputeTask, options: SubmitComputeOptions): ComputeJob {
    const requestId = `compute-${++this.sequence}`
    const submittedAt = performance.now()
    let resolve!: (result: ComputeResult) => void
    let reject!: (error: ComputeError) => void
    const promise = new Promise<ComputeResult>((yes, no) => { resolve = yes; reject = no })
    const handle = { requestId, promise, cancel: () => this.cancelJob(requestId), controlGoalSeek: (action: GoalSeekAction) => this.controlGoalSeek(requestId, action), controlSolver: (action: GoalSeekAction) => this.controlSolver(requestId, action) }
    try {
      if (this.disposed) throw new ComputeError('COMPUTE_DISPOSED', '计算服务已释放')
      if (!options) throw new ComputeError('COMPUTE_INVALID_INPUT', '必须提供计算上下文')
      this.validateContext(options.documentId, options.modelRevision)
      if (this.forgettingDocuments.has(options.documentId)) throw new ComputeError('COMPUTE_STALE_RESULT', '文档计算正在关闭')
      if (options.ownership !== 'copy' && options.ownership !== 'transfer') throw new ComputeError('COMPUTE_INVALID_INPUT', '必须明确缓冲区所有权')
      if (options.priority !== undefined && options.priority !== 'interactive' && options.priority !== 'background') throw new ComputeError('COMPUTE_INVALID_INPUT', '计算优先级不合法')
      if (options.signal && (typeof options.signal.aborted !== 'boolean' || typeof options.signal.addEventListener !== 'function' || typeof options.signal.removeEventListener !== 'function')) {
        throw new ComputeError('COMPUTE_INVALID_INPUT', '取消信号不合法')
      }
      if (options.signal?.aborted) throw new ComputeError('COMPUTE_CANCELLED', '计算已取消')
      if (options.timeoutMs !== undefined && !validDuration(options.timeoutMs)) throw new ComputeError('COMPUTE_INVALID_INPUT', '超时时间超出有效范围')
      const taskBudget = options.memoryBudgetBytes ?? this.memoryBudget
      if (!Number.isSafeInteger(taskBudget) || taskBudget < 1 || taskBudget > this.memoryBudget) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '任务内存预算必须在共享计算服务预算之内')
      validateTask(task, taskBudget)
      const memory = estimateTaskMemory(task)
      const pending = [...this.queue, ...(this.active ? [this.active] : [])]
      // Retained inputs plus the largest concurrent WASM/output allocation.
      const inputBytes = pending.reduce((sum, job) => sum + job.memory.inputBytes, memory.inputBytes)
      const maxExtra = pending.reduce((max, job) => Math.max(max, job.memory.estimatedPeakBytes - job.memory.inputBytes), memory.estimatedPeakBytes - memory.inputBytes)
      if (pending.length >= this.maxPending || inputBytes + maxExtra > this.memoryBudget) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '计算队列已达到任务或内存预算')
      const current = this.revisions.get(options.documentId)
      if (current !== undefined && options.modelRevision < current) throw new ComputeError('COMPUTE_STALE_RESULT', '不能提交旧模型版本的计算')
      // Take ownership immediately, even while the job is waiting for the Worker.
      const ownedTask = options.ownership === 'copy' ? cloneTask(task) : structuredClone(task, { transfer: transferTaskBuffers(task) })
      const control = createWasmTaskControl(ownedTask.kind, requestId, options.documentId, options.modelRevision, {
        maxInputBytes: taskBudget, maxOutputBytes: taskBudget, maxWorkingBytes: taskBudget,
      })
      const job: PendingJob = { requestId, documentId: options.documentId, modelRevision: options.modelRevision, control, task: ownedTask,
        options: { ...options }, resolve, reject, settled: false, memory, inputLength: ownedTask.kind === 'officePassword' ? ownedTask.params.spinCount : ownedTask.kind === 'textToColumns' ? ownedTask.params.sourceRows
          : ownedTask.kind === 'documentBidi' || ownedTask.kind === 'documentShaping' ? ownedTask.params.textUnits
          : ownedTask.kind === 'drawingmlEffects' ? ownedTask.params.width * ownedTask.params.height
          : ownedTask.kind === 'validationListQuery' || ownedTask.kind === 'removeDuplicates' ? ownedTask.params.rowCount
          : ownedTask.kind === 'checkboxCells' ? ownedTask.params.existingCount : ownedTask.kind === 'formulaBatch' ? ownedTask.params.expressionCount
          : ownedTask.kind === 'sheetRange' ? ownedTask.params.sourceCells + (ownedTask.cutSource?.values.length ?? 0)
          : ownedTask.kind === 'solver' || ownedTask.kind === 'goalSeek' || ownedTask.kind === 'formulaRecalculation' || ownedTask.kind === 'pivotReport' ? ownedTask.params.sourceCells
          : ownedTask.kind === 'formulaNumeric' ? ownedTask.left.length : ownedTask.values.length,
        progressUnits: progressUnits(ownedTask), submittedAt, functionController: new AbortController(), functionCalls: new Set() }
      this.setDocumentRevision(options.documentId, options.modelRevision)
      if (options.signal) {
        const signal = options.signal
        const abort = () => this.cancelJob(requestId)
        signal.addEventListener('abort', abort, { once: true })
        job.removeAbort = () => signal.removeEventListener('abort', abort)
      }
      if (!this.isCurrent(job) || options.signal?.aborted) {
        this.rejectJob(job, new ComputeError(options.signal?.aborted ? 'COMPUTE_CANCELLED' : 'COMPUTE_STALE_RESULT', '计算提交上下文已变化'))
        return handle
      }
      const background = job.options.priority === 'background'
      const firstBackground = this.queue.findIndex((queued) => queued.options.priority === 'background')
      if (!background && firstBackground >= 0) this.queue.splice(firstBackground, 0, job)
      else this.queue.push(job)
      // Deadlines include preparing, queueing and module initialization.
      const remainingMs = (options.timeoutMs ?? 30_000) - (performance.now() - submittedAt)
      if (remainingMs <= 0) this.cancelJob(requestId, new ComputeError('COMPUTE_TIMEOUT', '计算任务超时'))
      else job.deadline = setTimeout(() => this.cancelJob(requestId, new ComputeError('COMPUTE_TIMEOUT', '计算任务超时')), remainingMs)
      if (!job.settled) { this.ensureWorker(); this.dispatch() }
    } catch (error) { reject(normalizeComputeError(error)) }
    return handle
  }

  private controlGoalSeek(requestId: string, action: GoalSeekAction): boolean {
    const job = this.active?.requestId === requestId ? this.active : this.queue.find(job => job.requestId === requestId)
    if (!isGoalSeekAction(action) || !job || job.settled || job.control.kind !== 'goalSeek') return false
    if (job.goalSeekAction === 'stop') return action === 'stop'
    job.goalSeekAction = action
    if (job === this.active) this.worker?.postMessage({ type: 'goal-seek-control', context: job.control, action })
    return true
  }

  private controlSolver(requestId: string, action: GoalSeekAction): boolean {
    const job = this.active?.requestId === requestId ? this.active : this.queue.find(job => job.requestId === requestId)
    if (!isGoalSeekAction(action) || !job || job.settled || job.control.kind !== 'solver') return false
    if (job.solverAction === 'stop') return action === 'stop'
    job.solverAction = action
    if (job === this.active) this.worker?.postMessage({ type: 'solver-control', context: job.control, action })
    return true
  }

  dispose(): void {
    if (this.disposed) return
    this.disposed = true
    this.failWorker(new ComputeError('COMPUTE_DISPOSED', '计算服务已释放'))
    this.revisions.clear()
    this.documentInvalidatedThroughRequest.clear(); this.forgettingDocuments.clear()
  }

  private validateContext(documentId: string, revision: number): void {
    if (typeof documentId !== 'string' || !documentId.trim() || !Number.isSafeInteger(revision) || revision < 0) throw new ComputeError('COMPUTE_INVALID_INPUT', '必须提供文档 ID 和非负安全整数模型版本')
  }

  private ensureWorker(): void {
    if (this.worker || this.startingWorker || this.disposed || this.queue.length === 0) return
    const epoch = this.workerEpoch
    this.startingWorker = true
    try {
      const worker = this.workerFactory ? this.workerFactory() : new Worker(new URL('./compute.worker.ts', import.meta.url), { type: 'module', name: 'office-compute' })
      if (!worker || typeof worker !== 'object') throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '计算工厂没有返回独立可释放的 Worker')
      if (activeWorkerOwners.has(worker)) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '计算工厂不能在多个客户端间共享同一活动 Worker')
      activeWorkerOwners.add(worker)
      if (epoch !== this.workerEpoch || this.disposed) { this.releaseWorker(worker); return }
      this.worker = worker
      if (typeof worker.postMessage !== 'function' || typeof worker.terminate !== 'function') throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '计算工厂没有返回独立可释放的 Worker')
      worker.onmessage = (event: MessageEvent<unknown>) => { if (this.worker === worker) this.onMessage(event.data) }
      worker.onerror = (event: ErrorEvent) => { if (this.worker === worker) this.failWorker(new ComputeError('COMPUTE_WORKER_FAILED', '计算 Worker 运行失败', event.message)) }
      worker.onmessageerror = () => { if (this.worker === worker) this.failWorker(new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '计算 Worker 消息无法传输')) }
      if (epoch !== this.workerEpoch || this.worker !== worker || this.disposed) return
      const moduleUrl = this.options.wasmModuleUrl ?? new URL(`${import.meta.env?.BASE_URL ?? '/'}compute/office_compute.js`, location.href).href
      this.initTimer = setTimeout(() => {
        if (this.worker === worker) this.failWorker(new ComputeError('COMPUTE_WASM_LOAD_FAILED', '计算模块初始化超时'))
      }, this.options.initializationTimeoutMs ?? 15_000)
      worker.postMessage({ type: 'init', protocolVersion: COMPUTE_PROTOCOL_VERSION, moduleUrl })
    } catch (error) { if (epoch === this.workerEpoch) this.failWorker(normalizeComputeError(error, 'COMPUTE_WORKER_FAILED')) }
    finally {
      this.startingWorker = false
      if (epoch !== this.workerEpoch && !this.worker && !this.disposed && this.queue.length) this.ensureWorker()
    }
  }

  private dispatch(): void {
    if (!this.ready || !this.worker || this.active || this.disposed) return
    const job = this.queue.shift()
    if (!job) return
    if (job.settled || !this.isCurrent(job)) { this.rejectJob(job, new ComputeError('COMPUTE_STALE_RESULT', '计算版本已失效')); this.dispatch(); return }
    this.active = job
    job.dispatchedAt = performance.now()
    try {
      this.worker.postMessage({ type: 'run', context: job.control, task: job.task }, transferTaskBuffers(job.task))
      if (job.goalSeekAction) this.worker.postMessage({ type: 'goal-seek-control', context: job.control, action: job.goalSeekAction })
      if (job.solverAction) this.worker.postMessage({ type: 'solver-control', context: job.control, action: job.solverAction })
    } catch (error) { this.failWorker(normalizeComputeError(error, 'COMPUTE_WORKER_FAILED')) }
  }

  private onMessage(data: unknown): void {
    const protocolFailure = () => this.failWorker(new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '计算 Worker 消息结构或版本不合法'))
    if (!isRecord(data)) { protocolFailure(); return }
    if (data.type === 'ready') {
      if (this.ready || data.protocolVersion !== COMPUTE_PROTOCOL_VERSION || typeof data.engineVersion !== 'string' || !data.engineVersion.trim()) { protocolFailure(); return }
      clearTimeout(this.initTimer); this.ready = true; this.dispatch(); return
    }
    if (data.type === 'init-error') { if (isErrorData(data.error)) this.failWorker(normalizeComputeError(data.error)); else protocolFailure(); return }
    const job = this.active
    if (!job) return
    // Late events from an already completed request cannot complete the active job.
    if (isRecord(data.context) && typeof data.context.requestId === 'string' && data.context.requestId !== job.requestId) return
    if (!matchesWasmTaskControl(data.context, job.control)) { protocolFailure(); return }
    if (data.type === 'formula-function') {
      if ((job.control.kind !== 'formulaRecalculation' && job.control.kind !== 'formulaBatch' && job.control.kind !== 'goalSeek' && job.control.kind !== 'solver')
        || !Number.isSafeInteger(data.callId) || Number(data.callId) < 1 || job.functionCalls.has(Number(data.callId))
        || !isRecord(data.call) || !readFormulaValueBuffer(data.call.data, this.memoryBudget)
        || !(data.call.statePositions instanceof Uint32Array) || !job.options.onFormulaFunction) { protocolFailure(); return }
      if (job.settled || !this.isCurrent(job)) return
      const callId = Number(data.callId), worker = this.worker
      job.functionCalls.add(callId)
      const current = () => this.worker === worker && this.active === job && !job.settled && this.isCurrent(job)
      void (async () => {
        try {
          // The feature callback validates the full bound AST and typed slices.
          const result = await job.options.onFormulaFunction!(data.call as unknown as FormulaCustomCallPacket,
            { requestId: job.requestId, documentId: job.documentId, modelRevision: job.modelRevision, signal: job.functionController.signal })
          if (!current()) return
          if (!readFormulaValueBuffer(result.data, this.memoryBudget)) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '自定义函数返回缓冲区无效')
          worker?.postMessage({ type: 'formula-function-result', context: job.control, callId, result },
            customResultViews(result).map(view => view.buffer as ArrayBuffer))
        } catch (error) {
          if (current()) worker?.postMessage({ type: 'formula-function-error', context: job.control, callId, error: normalizeComputeError(error).toJSON() })
        } finally { job.functionCalls.delete(callId) }
      })()
      return
    }
    if (data.type === 'progress') {
      const progress = readProgress(data, job, job.progressUnits)
      if (!progress) { protocolFailure(); return }
      if (!job.settled && this.isCurrent(job)) {
        try { job.options.onProgress?.(progress) }
        catch (error) { this.cancelJob(job.requestId, normalizeComputeError(error)) }
      }
      return
    }
    if (data.type === 'cancelled') { this.rejectJob(job, new ComputeError('COMPUTE_CANCELLED', '计算已取消')); this.finishActive(job); return }
    if (data.type === 'error') {
      if (!isErrorData(data.error)) { protocolFailure(); return }
      const error = normalizeComputeError(data.error)
      if (error.code === 'COMPUTE_WASM_TRAP') this.failWorker(error)
      else { this.rejectJob(job, error); this.finishActive(job) }
      return
    }
    if (data.type !== 'result') { protocolFailure(); return }
    const result = readResult(data, job, job.control, job.task, job.memory, job.inputLength)
    if (!result) { protocolFailure(); return }
    if (!this.isCurrent(job)) this.rejectJob(job, new ComputeError('COMPUTE_STALE_RESULT', '旧计算结果已丢弃'))
    else if (!job.settled) {
      result.metrics.queueMs = (job.dispatchedAt ?? performance.now()) - job.submittedAt
      result.metrics.totalMs = performance.now() - job.submittedAt
      result.metrics.preparedInputCopies = job.options.ownership === 'copy' ? taskViews(job.task).length : 0
      result.metrics.preparedInputBytes = job.options.ownership === 'copy' ? job.memory.inputBytes : 0
      result.metrics.ownershipTransfers = job.options.ownership === 'transfer' ? taskViews(job.task).length : 0
      job.settled = true
      try {
        this.cleanupJob(job)
        if (this.isCurrent(job)) job.resolve(result)
        else job.reject(new ComputeError('COMPUTE_STALE_RESULT', '计算服务或模型在结果发布前已变化'))
      } catch (error) { job.reject(normalizeComputeError(error)) }
    }
    this.finishActive(job)
  }

  private cancelJob(requestId: string, error = new ComputeError('COMPUTE_CANCELLED', '计算已取消')): void {
    const queued = this.queue.findIndex((job) => job.requestId === requestId)
    if (queued >= 0) { const [job] = this.queue.splice(queued, 1); if (job) this.rejectJob(job, error); return }
    const job = this.active
    if (!job || job.requestId !== requestId || job.settled) return
    this.rejectJob(job, error)
    if (this.active !== job) return
    const worker = this.worker
    const reset = () => {
      if (this.active !== job) return
      this.active = null; this.stopWorker()
      this.ensureWorker(); this.dispatch()
    }
    this.cancellationTimer = setTimeout(reset, this.options.cancellationGraceMs ?? 250)
    try { worker?.postMessage({ type: 'cancel', context: job.control }) }
    catch { reset() }
  }

  private finishActive(job: PendingJob): void {
    if (this.active !== job) return
    clearTimeout(this.cancellationTimer); this.active = null; this.dispatch()
  }
  private cleanupJob(job: PendingJob): void { clearTimeout(job.deadline); job.removeAbort?.(); job.functionController.abort(); job.functionCalls.clear() }
  private rejectJob(job: PendingJob, error: ComputeError): void {
    if (!job.settled) {
      job.settled = true
      try { this.cleanupJob(job) }
      catch (failure) { error = new ComputeError(error.code, error.message, JSON.stringify({ task: error.toJSON(), cleanup: normalizeComputeError(failure).toJSON() })) }
      job.reject(error)
    }
  }
  private releaseWorker(worker: ComputeWorkerPort): ComputeError | undefined {
    let failure: ComputeError | undefined
    // Clear all handlers and attempt termination even if an adapter's setter
    // throws. The identity guard also rejects any retained late callback.
    for (const clear of [() => { worker.onmessage = null }, () => { worker.onerror = null }, () => { worker.onmessageerror = null },
      () => { if (typeof worker.terminate === 'function') worker.terminate() }]) {
      try { clear() } catch (error) { failure ??= normalizeComputeError(error, 'COMPUTE_WORKER_FAILED') }
    }
    activeWorkerOwners.delete(worker)
    return failure
  }
  private stopWorker(): ComputeError | undefined {
    clearTimeout(this.initTimer); clearTimeout(this.cancellationTimer)
    const worker = this.worker
    this.worker = null; this.ready = false; this.workerEpoch++
    if (worker) return this.releaseWorker(worker)
  }
  private failWorker(error: ComputeError): void {
    const jobs = [...(this.active ? [this.active] : []), ...this.queue]
    this.queue = []; this.active = null
    const disposal = this.stopWorker()
    if (disposal) error = new ComputeError(error.code, error.message, JSON.stringify({ task: error.toJSON(), workerDisposal: disposal.toJSON() }))
    // Detach before abort callbacks run: a callback may submit work with the
    // replacement factory, which must never be erased by the old owner.
    for (const job of jobs) this.rejectJob(job, error)
  }
}
