import type { WorkbookModel } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { ComputeError, normalizeComputeError } from '../../compute/errors.ts'
import type { ComputeProgress } from '../../compute/protocol.ts'
import type { HistorySavepoint } from '../../platform/history/history-types.ts'
import type { FormulaRecalculationCandidate, SubmitFormulaRecalculationOptions } from './formula-recalculation-service.ts'
import type { WorkbookFormulaTaskState } from './formula-task-store.ts'
import type { FormulaCustomFunctionSnapshot } from './formula-custom-functions.ts'

export interface FormulaRecalculationPort {
  recalculate(workbook: WorkbookModel, options: SubmitFormulaRecalculationOptions): Promise<FormulaRecalculationCandidate>
  setRevision(documentId: string, revision: number): void
  isCurrent(candidate: Pick<FormulaRecalculationCandidate, 'documentId' | 'modelRevision'> & { requestId?: string }): boolean
  cancel(documentId?: string): void
  forgetDocument(documentId: string): void
  dispose(): void
}
export interface WorkbookFormulaContext {
  documentId: string
  modelRevision: number
  history: HistorySavepoint
  historyOwner: object
  userId: string
  region: string
  customFunctionGeneration?: number
}
export interface WorkbookFormulaHost {
  read(documentId: string): WorkbookModel | undefined
  capture(documentId: string): WorkbookFormulaContext
  current(context: WorkbookFormulaContext): boolean
  customFunctions?(): FormulaCustomFunctionSnapshot
  publish(source: WorkbookModel, candidate: FormulaRecalculationCandidate, context: WorkbookFormulaContext): number
  state(documentId: string, state: WorkbookFormulaTaskState): void
  started(context: WorkbookFormulaContext, generation: number, forceCalculation: boolean): void
  progress(context: WorkbookFormulaContext, generation: number, progress: ComputeProgress): void
  applied(context: WorkbookFormulaContext, generation: number, modelRevision: number, candidate: FormulaRecalculationCandidate, source: WorkbookModel): void
  ended(context: WorkbookFormulaContext, generation: number, status: 'applied' | 'cancelled' | 'failed', error?: ComputeError): void
}
interface Calculation {
  generation: number
  context: WorkbookFormulaContext
  controller: AbortController
  source: WorkbookModel
  promise: Promise<void>
  superseded: Promise<void>
  forceCalculation: boolean
  started: boolean
  ended: boolean
}
export interface WaitForWorkbookFormulaOptions { timeoutMs?: number; signal?: AbortSignal }

/** One live calculation per workbook. An owner/generation check supplements
 * protocol revisions so closing and reopening the same ID cannot adopt results. */
export class WorkbookFormulaCoordinator {
  private readonly tasks = new Map<string, Calculation>()
  private readonly generations = new Map<string, number>()
  private readonly failures = new Map<string, { context: WorkbookFormulaContext; error: ComputeError }>()
  private disposed = false
  private readonly service: FormulaRecalculationPort
  private readonly host: WorkbookFormulaHost
  constructor(service: FormulaRecalculationPort, host: WorkbookFormulaHost) {
    this.service = service
    this.host = host
  }

  request(documentId: string, options: { previous?: WorkbookModel; forceCalculation?: boolean;
    initialCalculation?: 'forced' | 'whenEmpty' } = {}): Promise<void> {
    if (this.disposed) return Promise.reject(new ComputeError('COMPUTE_DISPOSED', '公式计算宿主已释放'))
    const source = this.host.read(documentId)
    if (!source) return Promise.reject(new ComputeError('COMPUTE_STALE_RESULT', '工作簿已关闭'))
    const context = this.host.capture(documentId)
    const customFunctions = this.host.customFunctions?.()
    const previous = this.tasks.get(documentId)
    if (previous && !previous.controller.signal.aborted && !previous.ended
      && this.host.current(previous.context) && !options.forceCalculation) return previous.promise
    const generation = this.nextGeneration(documentId)
    this.failures.delete(documentId)
    const controller = new AbortController()
    const task: Calculation = { context, generation, controller, source: cloneModel(source), forceCalculation: options.forceCalculation === true, started: false, ended: false,
      promise: Promise.resolve(),
      superseded: new Promise<void>(resolve => controller.signal.addEventListener('abort', () => resolve(), { once: true })) }
    const previousWorkbook = options.previous ? cloneModel(options.previous) : undefined
    // Start after the content history transaction and its observers have settled.
    task.promise = Promise.resolve().then(async () => {
      const check = () => {
        if (this.disposed || controller.signal.aborted || this.tasks.get(documentId) !== task) throw new ComputeError('COMPUTE_CANCELLED', '公式计算已取消')
        if (!this.host.current(context)) throw new ComputeError('COMPUTE_STALE_RESULT', '公式计算的文档、历史、用户或区域设置已变化')
        customFunctions?.assertCurrent()
      }
      try {
        check()
        this.host.state(documentId, { generation, modelRevision: context.modelRevision, status: 'calculating', forceCalculation: task.forceCalculation })
        check()
        task.started = true
        this.host.started(context, generation, task.forceCalculation)
        check()
        const candidate = await this.service.recalculate(task.source, { documentId, modelRevision: context.modelRevision,
          userId: context.userId, numberFormatLocale: context.region, previous: previousWorkbook, signal: controller.signal,
          customFunctions, initialCalculation: options.initialCalculation,
          onProgress: progress => {
            if (!this.host.current(context) || controller.signal.aborted || this.tasks.get(documentId) !== task) return
            this.host.state(documentId, { generation, modelRevision: context.modelRevision, status: 'calculating',
              forceCalculation: task.forceCalculation, progress })
            this.host.progress(context, generation, progress)
          } })
        check()
        if (candidate.documentId !== documentId || candidate.modelRevision !== context.modelRevision || !this.service.isCurrent(candidate)) {
          throw new ComputeError('COMPUTE_STALE_RESULT', '公式结果不属于当前请求')
        }
        const modelRevision = this.host.publish(task.source, candidate, context)
        if (this.tasks.get(documentId) !== task || controller.signal.aborted) return
        this.host.state(documentId, { generation, modelRevision, status: 'applied', forceCalculation: task.forceCalculation, requestId: candidate.requestId })
        this.host.applied(context, generation, modelRevision, candidate, task.source)
        this.endTask(task, 'applied')
      } catch (error) {
        const failure = normalizeComputeError(error)
        const cancelled = failure.code === 'COMPUTE_CANCELLED' || failure.code === 'COMPUTE_STALE_RESULT' || failure.code === 'COMPUTE_DISPOSED'
        if (this.tasks.get(documentId) === task) {
          // A failure observer can immediately schedule the same revision again.
          this.tasks.delete(documentId)
          if (!cancelled && this.host.current(context)) this.failures.set(documentId, { context, error: failure })
          this.host.state(documentId, { generation, modelRevision: context.modelRevision,
            status: cancelled ? 'cancelled' : 'failed', forceCalculation: task.forceCalculation,
            ...(cancelled ? {} : { error: failure.toJSON() }) })
        }
        this.endTask(task, cancelled ? 'cancelled' : 'failed', cancelled ? undefined : failure)
        if (!cancelled) throw failure
      } finally { if (this.tasks.get(documentId) === task) this.tasks.delete(documentId) }
    })
    // Automatic scheduling has an observable error state; it cannot leak an
    // unhandled rejection. Explicit waits still receive the original rejection.
    void task.promise.catch(() => undefined)
    // Subscribers must see the real promise before the first state notification.
    this.tasks.set(documentId, task)
    previous?.controller.abort()
    this.service.cancel(documentId)
    if (previous) this.endTask(previous, 'cancelled')
    if (this.tasks.get(documentId) === task && !controller.signal.aborted) {
      this.host.state(documentId, { generation, modelRevision: context.modelRevision, status: 'queued', forceCalculation: task.forceCalculation })
    }
    return task.promise
  }

  /** Live and already prepared publications use one monotonic sequence. */
  nextGeneration(documentId: string): number {
    const generation = (this.generations.get(documentId) ?? 0) + 1
    this.generations.set(documentId, generation)
    return generation
  }

  private endTask(task: Calculation, status: 'applied' | 'cancelled' | 'failed', error?: ComputeError): void {
    if (!task.started || task.ended || this.disposed) return
    task.ended = true
    this.host.ended(task.context, task.generation, status, error)
  }

  invalidate(documentId: string, revision: number): void {
    const task = this.tasks.get(documentId)
    task?.controller.abort()
    if (task) this.endTask(task, 'cancelled')
    this.service.setRevision(documentId, revision)
    this.failures.delete(documentId)
  }
  stop(documentId?: string): void {
    for (const [id, task] of this.tasks) if (documentId === undefined || documentId === id) {
      if (this.host.current(task.context)) this.failures.set(id, { context: task.context, error: new ComputeError('COMPUTE_CANCELLED', '公式计算已停止') })
      task.controller.abort()
      this.endTask(task, 'cancelled')
    }
    this.service.cancel(documentId)
  }
  forgetDocument(documentId: string): void {
    const task = this.tasks.get(documentId)
    task?.controller.abort()
    if (task) this.endTask(task, 'cancelled')
    this.tasks.delete(documentId); this.failures.delete(documentId); this.generations.delete(documentId)
    this.service.forgetDocument(documentId)
  }
  async wait(documentId: string, options: WaitForWorkbookFormulaOptions = {}): Promise<void> {
    if (options.timeoutMs !== undefined && (!Number.isFinite(options.timeoutMs) || options.timeoutMs <= 0 || options.timeoutMs > 2_147_483_647)) {
      throw new ComputeError('COMPUTE_INVALID_INPUT', '公式等待超时无效')
    }
    if (options.signal?.aborted) throw new ComputeError('COMPUTE_CANCELLED', '公式等待已取消')
    const owner = this.host.capture(documentId)
    let timer: ReturnType<typeof setTimeout> | undefined
    let timedOut = false
    let abort: (() => void) | undefined
    const interruption = new Promise<never>((_, reject) => {
      if (options.timeoutMs !== undefined) timer = setTimeout(() => { timedOut = true; reject(new ComputeError('COMPUTE_TIMEOUT', '等待公式结果超时')) }, options.timeoutMs)
      if (options.signal) {
        abort = () => reject(new ComputeError('COMPUTE_CANCELLED', '公式等待已取消'))
        options.signal.addEventListener('abort', abort, { once: true })
      }
    })
    try {
      while (true) {
        if (options.signal?.aborted) throw new ComputeError('COMPUTE_CANCELLED', '公式等待已取消')
        if (this.disposed || !this.host.read(documentId)) throw new ComputeError('COMPUTE_STALE_RESULT', '等待公式期间工作簿已关闭')
        const current = this.host.capture(documentId)
        if (current.historyOwner !== owner.historyOwner || current.history.generation !== owner.history.generation) {
          throw new ComputeError('COMPUTE_STALE_RESULT', '等待公式期间工作簿宿主已更换')
        }
        const task = this.tasks.get(documentId)
        if (task && !task.controller.signal.aborted) {
          // A superseded Worker may still be unwinding. Readers follow the new
          // generation immediately, even if the old port never acknowledges it.
          try { await Promise.race([task.promise, task.superseded, interruption]) }
          catch (error) {
            const failure = normalizeComputeError(error)
            if (timedOut || options.signal?.aborted || this.disposed) throw failure
            // A failed superseded request cannot reject a wait for newer inputs.
            if (this.host.current(task.context) && !this.tasks.has(documentId)) throw failure
          }
          continue
        }
        const failure = this.failures.get(documentId)
        if (failure && this.host.current(failure.context)) throw failure.error
        return
      }
    }
    finally { if (timer !== undefined) clearTimeout(timer); if (abort) options.signal?.removeEventListener('abort', abort) }
  }
  dispose(): void {
    if (this.disposed) return
    this.disposed = true; this.stop(); this.tasks.clear(); this.failures.clear(); this.generations.clear(); this.service.dispose()
  }
}
