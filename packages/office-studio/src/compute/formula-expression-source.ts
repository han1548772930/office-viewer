import type { WorkbookModel } from '../domain/model.ts'
import type { FormulaCustomFunctionSnapshot, FormulaCustomFunctionHost } from '../features/formula/formula-custom-functions.ts'
import type { FormulaValue } from '../features/formula/formula-types.ts'
import { ComputeError, normalizeComputeError } from './errors.ts'
import { isRecord, type ComputeMetrics } from './protocol.ts'
import { encodeFormulaWorkbook, yieldFormulaHost } from './formula-workbook-codec.ts'
import { formulaWorkbookByteLength, formulaWorkbookViews, type FormulaRecalculationParams } from './formula-workbook-protocol.ts'
import { encodeFormulaValues, decodeFormulaValues, formulaValueBufferViews } from './formula-value-buffer.ts'
import { defaultFormulaCalculatedCellBudget } from './formula-memory-budget.ts'
import { estimateFormulaBatchMemory, readFormulaBatchOutput } from './formula-batch-tasks.ts'
import type { FormulaBatchTask } from './formula-batch-protocol.ts'
import { createWasmTaskControl, isWasmTaskMetrics, matchesWasmTaskControl, type WasmTaskControl } from '../platform/wasm/task-protocol.ts'
import { customResultViews } from './formula-custom-codec.ts'
import type { FormulaCustomCallPacket } from './formula-custom-protocol.ts'
import type { ComputeWorkerPort } from './client.ts'
import type { Disposable } from '../api/events.ts'

export interface PreparedFormulaExpression { sheetIndex: number; row: number; column: number; formula: string }
export interface FormulaExpressionSourceOptions {
  documentId: string; modelRevision: number; userId: string; region?: string; signal: AbortSignal
  assertCurrent(): void
  customFunctions?: FormulaCustomFunctionSnapshot
  memoryBudgetBytes?: number; timeoutMs?: number; wasmModuleUrl?: string; workerFactory?: () => ComputeWorkerPort
}
interface Pending { context: WasmTaskControl; resolve(value: Record<string, unknown>): void; reject(error: unknown): void; timer: ReturnType<typeof setTimeout> }

/** Retains one encoded/decoded revision in one Worker. A source replacement,
 * cancellation, timeout or unmount terminates the Worker, including sync work.
 * Numeric kernels and custom callbacks use the existing authoritative engine. */
export class FormulaExpressionSource {
  readonly metrics: { sourceBytes: number; sourceTransfers: number; expressionBytes: number; expressionTransfers: number; peakWasmBytes: number; taskCount: number; tasks: ComputeMetrics[] } = {
    sourceBytes: 0, sourceTransfers: 0, expressionBytes: 0, expressionTransfers: 0, peakWasmBytes: 0, taskCount: 0, tasks: [] }
  private worker?: ComputeWorkerPort
  private pending?: Pending
  private initialized?: Promise<void>
  private params?: FormulaRecalculationParams
  private host?: FormulaCustomFunctionHost
  private sequence = 0
  private disposed = false
  private terminalError?: ComputeError
  private sourcePeak = 0
  private evaluating = false
  private readonly controller = new AbortController()
  private readonly registration?: Disposable
  private readonly budget: number
  private readonly workbook: WorkbookModel
  private readonly options: FormulaExpressionSourceOptions
  constructor(workbook: WorkbookModel, options: FormulaExpressionSourceOptions) {
    this.workbook = workbook; this.options = options
    this.budget = options.memoryBudgetBytes ?? 256 * 1024 * 1024
    if (!Number.isSafeInteger(this.budget) || this.budget <= 0 || this.budget > 0xffff_ffff
      || options.timeoutMs !== undefined && (!Number.isFinite(options.timeoutMs) || options.timeoutMs <= 0 || options.timeoutMs > 2_147_483_647)) {
      throw new ComputeError('COMPUTE_INVALID_INPUT', '公式准备预算或超时无效。')
    }
    options.signal.addEventListener('abort', this.abort, { once: true })
    this.registration = options.customFunctions?.onInvalidated(this.abort)
    if (options.signal.aborted) this.abort()
  }
  private readonly abort = () => this.dispose()
  private check = () => {
    if (this.terminalError) throw this.terminalError
    if (this.disposed || this.options.signal.aborted) throw new ComputeError('COMPUTE_CANCELLED', '公式准备已取消。')
    this.options.assertCurrent(); this.options.customFunctions?.assertCurrent()
  }
  dispose(): void {
    if (this.disposed) return
    this.disposed = true; this.controller.abort(); this.options.signal.removeEventListener('abort', this.abort); this.registration?.dispose()
    this.worker?.terminate(); this.worker = undefined; this.host = undefined
    if (this.pending) { clearTimeout(this.pending.timer); this.pending.reject(this.terminalError ?? new ComputeError('COMPUTE_CANCELLED', '公式准备已取消。')); this.pending = undefined }
  }
  private readonly expire = () => {
    this.terminalError = new ComputeError('COMPUTE_TIMEOUT', '公式准备超时。')
    this.dispose()
  }
  private request(type: 'source' | 'expressions', data: Record<string, unknown>, transfer: ArrayBuffer[]): Promise<Record<string, unknown>> {
    this.check()
    if (this.pending || !this.worker) throw new ComputeError('COMPUTE_NOT_READY', '公式准备正在处理其他批次。')
    const context = createWasmTaskControl('formulaBatch', `expressions-${++this.sequence}`, this.options.documentId, this.options.modelRevision,
      { maxInputBytes: this.budget, maxOutputBytes: this.budget, maxWorkingBytes: this.budget })
    return new Promise((resolve, reject) => {
      const timer = setTimeout(this.expire, this.options.timeoutMs ?? 30_000)
      this.pending = { context, resolve, reject, timer }
      try { this.worker!.postMessage({ type, context, ...data }, transfer) }
      catch (error) { reject(error); this.dispose() }
    })
  }
  private async initialize(): Promise<void> {
    this.check()
    const snapshot = await encodeFormulaWorkbook(this.workbook.id ? this.workbook : { ...this.workbook, id: this.options.documentId }, this.budget, this.check)
    this.check()
    const maxCalculatedCells = defaultFormulaCalculatedCellBudget(snapshot, undefined, this.budget), now = new Date(), randomSeed = (Date.now() ^ Math.floor(Math.random() * 0x1_0000_0000)) >>> 0
    this.params = { sourceCells: snapshot.values.length, previousCells: 0, maxCalculatedCells, userId: this.options.userId,
      now: now.getTime(), randomSeed, numberFormatLocale: this.options.region,
      customFunctions: this.options.customFunctions?.descriptors.map(entry => ({ ...entry })) }
    const empty = await encodeFormulaValues([], this.budget, this.check, yieldFormulaHost)
    this.sourcePeak = estimateFormulaBatchMemory({ kind: 'formulaBatch', snapshot, positions: new Uint32Array(0), formulas: empty,
      params: { ...this.params, expressionCount: 0 } }).estimatedPeakBytes - formulaValueBufferViews(empty).reduce((sum, view) => sum + view.byteLength * 2, 0)
    if (this.sourcePeak > this.budget) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '公式准备来源超过工作内存预算。')
    this.worker = this.options.workerFactory?.() ?? new Worker(new URL('./formula-expression-source.worker.ts', import.meta.url), { type: 'module', name: 'office-formula-expressions' })
    this.worker.onmessage = event => { void this.receive(event.data) }
    this.worker.onerror = () => { this.pending?.reject(new ComputeError('COMPUTE_WORKER_FAILED', '公式准备 Worker 已退出。')); this.dispose() }
    this.worker.onmessageerror = () => { this.pending?.reject(new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '公式准备消息无法解码。')); this.dispose() }
    this.metrics.sourceBytes = formulaWorkbookByteLength(snapshot); this.metrics.sourceTransfers = formulaWorkbookViews(snapshot).length
    const response = await this.request('source', { snapshot, moduleUrl: this.options.wasmModuleUrl
      ?? new URL(`${import.meta.env?.BASE_URL ?? '/'}compute/office_compute.js`, location.href).href }, formulaWorkbookViews(snapshot).map(view => view.buffer as ArrayBuffer))
    if (response.type !== 'ready') throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '公式准备来源响应无效。')
    this.check()
  }
  private async receive(data: unknown): Promise<void> {
    const pending = this.pending
    if (!pending || !isRecord(data) || !matchesWasmTaskControl(data.context, pending.context)) return
    try {
      this.check()
      if (data.type === 'formula-function') {
        if (!Number.isSafeInteger(data.callId) || !isRecord(data.call)) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '公式回调响应无效。')
        try {
          if (!this.host) throw new ComputeError('COMPUTE_INVALID_INPUT', '公式准备缺少自定义函数宿主。')
          const result = await this.host.invoke(data.call as unknown as FormulaCustomCallPacket, this.controller.signal)
          this.check(); if (this.pending !== pending) return
          this.worker!.postMessage({ type: 'formula-function-result', context: pending.context, callId: data.callId, result }, customResultViews(result).map(view => view.buffer as ArrayBuffer))
        } catch (error) {
          if (this.pending === pending) this.worker?.postMessage({ type: 'formula-function-error', context: pending.context, callId: data.callId, error: normalizeComputeError(error).toJSON() })
        }
        return
      }
      if (data.type === 'error') throw normalizeComputeError(data.error)
      clearTimeout(pending.timer); this.pending = undefined; pending.resolve(data)
    } catch (error) { pending.reject(error); this.dispose() }
  }
  async evaluate(expressions: readonly PreparedFormulaExpression[]): Promise<Array<FormulaValue | undefined>> {
    if (this.evaluating) throw new ComputeError('COMPUTE_NOT_READY', '公式准备不能并发执行。')
    this.evaluating = true
    // Includes source encoding and output decoding, both of which yield and
    // check cancellation; the deadline is not limited to Worker execution.
    const timer = setTimeout(this.expire, this.options.timeoutMs ?? 30_000)
    try { return await this.evaluateBatch(expressions) }
    catch (error) { this.dispose(); throw error }
    finally { clearTimeout(timer); this.evaluating = false; this.host = undefined }
  }
  private async evaluateBatch(expressions: readonly PreparedFormulaExpression[]): Promise<Array<FormulaValue | undefined>> {
    this.check(); await (this.initialized ??= this.initialize()); this.check()
    const formulas = await encodeFormulaValues(expressions.map(item => item.formula), this.budget, this.check, yieldFormulaHost)
    const positions = new Uint32Array(expressions.length * 3)
    expressions.forEach((item, index) => positions.set([item.sheetIndex, item.row, item.column], index * 3))
    if (this.sourcePeak + positions.byteLength * 2 + formulaValueBufferViews(formulas).reduce((sum, view) => sum + view.byteLength * 2, 0) + expressions.length * 160 > this.budget) {
      throw new ComputeError('COMPUTE_MEMORY_LIMIT', '公式表达式批次超过预算。')
    }
    const params = { ...this.params!, expressionCount: expressions.length }
    const inputBytes = positions.byteLength + formulaValueBufferViews(formulas).reduce((sum, view) => sum + view.byteLength, 0)
    this.host = this.options.customFunctions?.createHost(this.workbook, { userId: this.options.userId, numberFormatLocale: this.options.region,
      now: new Date(params.now), randomSeed: params.randomSeed, maxCalculatedCells: params.maxCalculatedCells, maxBytes: this.budget, checkCurrent: this.check })
    const data = await this.request('expressions', { positions, formulas, params }, [...formulaValueBufferViews(formulas), positions].map(view => view.buffer as ArrayBuffer))
    this.check()
    // Output validation only needs expression/output budgets, not retained source buffers.
    const output = readFormulaBatchOutput(data.output, { params } as FormulaBatchTask)
    if (data.type !== 'result' || !output || !isRecord(data.metrics) || !isWasmTaskMetrics(data.metrics)
      || !Number.isSafeInteger(data.wasmMemoryBytes) || Number(data.wasmMemoryBytes) < 0
      || data.metrics.inputBytes !== inputBytes || data.metrics.estimatedPeakBytes !== this.sourcePeak + inputBytes * 2 + expressions.length * 160
      || data.metrics.transport.inputBytes !== inputBytes || data.metrics.transport.inputTransfers !== 5
      || data.metrics.transport.outputBytes !== output.positions.byteLength + formulaValueBufferViews(output.data).reduce((sum, view) => sum + view.byteLength, 0)
      || data.metrics.transport.outputTransfers !== 5 || data.metrics.transport.structuredResultMessages !== 1) {
      throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '公式准备结果或传输计量无效。')
    }
    const values = await decodeFormulaValues(output.data, this.check, yieldFormulaHost), result: Array<FormulaValue | undefined> = []
    let consumed = 0
    for (let index = 0; index < expressions.length; index++) {
      const [start, rows, columns, array, valid] = output.positions.subarray(index * 5, index * 5 + 5)
      if (valid! > 1 || array! > 1 || valid === 0 && (start !== 0 || rows !== 0 || columns !== 0 || array !== 0)
        || valid === 1 && (start !== consumed || rows! < 1 || columns! < 1 || rows! > 1_048_576 || columns! > 16_384
          || start! + rows! * columns! > values.length || array === 0 && rows! * columns! !== 1)) {
        throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '公式准备结果切片无效。')
      }
      result.push(valid ? values[start!] : undefined)
      if (valid) consumed += rows! * columns!
    }
    if (consumed !== values.length) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '公式准备包含未声明的结果。')
    this.metrics.tasks.push(data.metrics as unknown as ComputeMetrics)
    this.metrics.taskCount++; this.metrics.expressionBytes += inputBytes; this.metrics.expressionTransfers += 5
    this.metrics.peakWasmBytes = Math.max(this.metrics.peakWasmBytes, Number(data.wasmMemoryBytes))
    // Keep recent raw task measurements bounded; whole-run counters remain available.
    if (this.metrics.tasks.length > 128) this.metrics.tasks.shift()
    this.host = undefined
    this.check(); return result
  }
}
