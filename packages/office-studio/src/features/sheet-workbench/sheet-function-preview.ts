import type { Disposable } from '../../api/events.ts'
import type { WorkbookModel } from '../../domain/model.ts'
import type { OfficeComputeClient } from '../../compute/client.ts'
import { ComputeError } from '../../compute/errors.ts'
import type { FormulaBatchArgumentPreview, FormulaBatchOutput } from '../../compute/formula-batch-protocol.ts'
import { encodeFormulaWorkbook, yieldFormulaHost } from '../../compute/formula-workbook-codec.ts'
import { decodeFormulaValues, encodeFormulaValues } from '../../compute/formula-value-buffer.ts'
import { defaultFormulaCalculatedCellBudget } from '../../compute/formula-memory-budget.ts'
import type { FormulaCustomFunctionSnapshot, FormulaCustomHostOptions } from '../formula/formula-custom-functions.ts'
import type { FormulaCustomResult } from '../formula/formula-custom-runtime.ts'
import { isFormulaError, type FormulaValue } from '../formula/formula-types.ts'
import type { WorkbookFormulaClock } from '../formula/workbook-formula-clock.ts'

export interface SheetFunctionPreviewRequest {
  name: string
  arguments: Array<{ id: string; text: string }>
  functionFormula?: string
  formula?: string
}
export interface SheetFunctionPreviewValue {
  kind: 'value' | 'binding' | 'function' | 'unevaluated' | 'invalid'
  value?: FormulaCustomResult
  rows?: number
  columns?: number
  truncated?: boolean
}
export interface SheetFunctionPreviewResult {
  arguments: Record<string, SheetFunctionPreviewValue>
  functionResult?: SheetFunctionPreviewValue
  formulaResult?: SheetFunctionPreviewValue
}
export interface SheetFunctionPreviewState {
  request: SheetFunctionPreviewRequest
  status: 'pending' | 'ready' | 'error'
  result?: SheetFunctionPreviewResult
  error?: string
}
/** A feature-owned read lease. No candidate here can publish author content. */
export interface SheetFunctionPreviewContext extends Disposable {
  documentId: string
  modelRevision: number
  owner: object
  sheetId: string
  row: number
  column: number
  userId: string
  region: string
  clock: WorkbookFormulaClock
  customFunctions?: FormulaCustomFunctionSnapshot
  canReadRange?: FormulaCustomHostOptions['canReadRange']
  assertCurrent(): void
  onInvalidated(callback: () => void): Disposable
  prepareExpressions(formulas: readonly string[], check: () => void): Promise<{ workbook: WorkbookModel; formulas: string[] }>
}
export interface SheetFunctionPreviewPlan {
  formulas: string[]
  arguments: Array<{ id: string; expression: number }>
  functionExpression?: number
  formulaExpression?: number
  argumentPreview?: FormulaBatchArgumentPreview
}

/** Completed calls observe their actual arguments. Incomplete calls can still
 * preview each supplied expression through the same Worker evaluator. */
export function planSheetFunctionPreview(request: SheetFunctionPreviewRequest): SheetFunctionPreviewPlan {
  if (!request || typeof request.name !== 'string' || !Array.isArray(request.arguments) || request.arguments.length > 255) {
    throw new ComputeError('COMPUTE_INVALID_INPUT', '函数预览请求无效')
  }
  const formulas: string[] = [], argumentsPlan: SheetFunctionPreviewPlan['arguments'] = [], ids = new Set<string>()
  const append = (formula: string): number => {
    if (typeof formula !== 'string' || formula.length > 1_048_576) throw new ComputeError('COMPUTE_INVALID_INPUT', '函数预览表达式超过预算')
    formulas.push(formula); return formulas.length - 1
  }
  const functionExpression = request.functionFormula === undefined ? undefined : append(request.functionFormula)
  const observed: NonNullable<SheetFunctionPreviewPlan['argumentPreview']>['arguments'] = []
  for (const [argument, input] of request.arguments.entries()) {
    if (!input || typeof input.id !== 'string' || !input.id || ids.has(input.id) || typeof input.text !== 'string') {
      throw new ComputeError('COMPUTE_INVALID_INPUT', '函数预览参数无效或重复')
    }
    ids.add(input.id)
    if (functionExpression === undefined && !input.text.trim()) continue
    const expression = append(`=${input.text.trim()}`)
    argumentsPlan.push({ id: input.id, expression })
    if (functionExpression !== undefined) observed.push({ expression, argument })
  }
  const formulaExpression = request.formula === undefined ? functionExpression
    : request.formula === request.functionFormula ? functionExpression : append(request.formula)
  return { formulas, arguments: argumentsPlan, functionExpression, formulaExpression,
    ...(functionExpression === undefined ? {} : { argumentPreview: { functionExpression, arguments: observed, maxSampleCells: 32 } }) }
}

export async function decodeSheetFunctionPreview(output: FormulaBatchOutput, plan: SheetFunctionPreviewPlan,
  check: () => void): Promise<SheetFunctionPreviewResult> {
  if (output.positions.length !== plan.formulas.length * 5 || Boolean(output.argumentPreview) !== Boolean(plan.argumentPreview)
    || output.argumentPreview?.length !== plan.argumentPreview?.arguments.length) {
    throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '函数预览结果数量不匹配')
  }
  const values = await decodeFormulaValues(output.data, check, yieldFormulaHost), expressions: SheetFunctionPreviewValue[] = []
  let consumed = 0
  for (let index = 0; index < plan.formulas.length; index++) {
    const [start, rows, columns, array, valid] = output.positions.subarray(index * 5, index * 5 + 5)
    if (valid! > 1 || array! > 1 || valid === 0 && (start !== 0 || rows !== 0 || columns !== 0 || array !== 0)
      || valid === 1 && (start !== consumed || rows! < 1 || columns! < 1 || rows! > 1_048_576 || columns! > 16_384
        || start! + rows! * columns! > values.length || array === 0 && rows! * columns! !== 1)) {
      throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '函数预览结果切片无效')
    }
    expressions.push(valid === 0 ? { kind: 'invalid' } : { kind: 'value', rows, columns, truncated: false,
      value: array ? { kind: 'array', rows: rows!, columns: columns!, values: values.slice(start, start! + rows! * columns!) } : values[start!]! })
    if (valid) consumed += rows! * columns!
    if (index % 64 === 0) { await yieldFormulaHost(); check() }
  }
  if (consumed !== values.length) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '函数预览包含未声明值')
  for (const [index, target] of plan.argumentPreview?.arguments.entries() ?? []) {
    const state = output.argumentPreview![index]!, value = expressions[target.expression]!
    if (state.kind === 'unevaluated' || state.kind === 'invalid') {
      if (value.kind !== 'invalid') throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '未求值参数不能含有计算结果')
      expressions[target.expression] = { kind: state.kind }
    } else {
      if (value.kind !== 'value') throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '已求值参数缺少结果')
      const sample = value.rows! * value.columns!
      if (state.kind === 'value' && (sample > plan.argumentPreview!.maxSampleCells || !state.truncated && sample !== state.rows! * state.columns!
        || state.truncated && sample >= state.rows! * state.columns!)) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '函数参数采样形状无效')
      if (state.kind !== 'value' && (sample !== 1 || typeof value.value !== 'string')) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '函数参数绑定值无效')
      expressions[target.expression] = { ...value, ...state }
    }
  }
  const argumentsResult: SheetFunctionPreviewResult['arguments'] = Object.create(null)
  for (const argument of plan.arguments) argumentsResult[argument.id] = expressions[argument.expression]!
  check()
  return { arguments: argumentsResult, functionResult: plan.functionExpression === undefined ? undefined : expressions[plan.functionExpression],
    formulaResult: plan.formulaExpression === undefined ? undefined : expressions[plan.formulaExpression] }
}

/** Stop awaiting a superseded preparation immediately. The underlying encoder
 * still uses check at each yield, and its eventual rejection remains handled. */
function waitForPreview<T>(pending: Promise<T>, signal: AbortSignal, check: () => void): Promise<T> {
  return new Promise<T>((resolve, reject) => {
    const aborted = () => {
      signal.removeEventListener('abort', aborted)
      try { check(); reject(new ComputeError('COMPUTE_CANCELLED', '函数预览已取消')) } catch (error) { reject(error) }
    }
    signal.addEventListener('abort', aborted, { once: true })
    pending.then(value => {
      signal.removeEventListener('abort', aborted)
      try { check(); resolve(value) } catch (error) { reject(error) }
    }, error => { signal.removeEventListener('abort', aborted); reject(error) })
    if (signal.aborted) aborted()
  })
}

/** An independent, cancellable Worker owner for derived wizard values. */
export class SheetFunctionPreviewService {
  private readonly pending = new Set<AbortController>()
  private readonly owners = new Map<string, object>()
  private disposed = false
  private readonly compute: OfficeComputeClient
  constructor(compute: OfficeComputeClient) {
    this.compute = compute
  }
  dispose(): void {
    if (this.disposed) return
    this.disposed = true
    for (const controller of this.pending) controller.abort()
    this.pending.clear(); this.owners.clear(); this.compute.dispose()
  }
  async calculate(request: SheetFunctionPreviewRequest, source: SheetFunctionPreviewContext, signal?: AbortSignal): Promise<SheetFunctionPreviewResult> {
    const controller = new AbortController(), registry = source.customFunctions, started = performance.now(), timeoutMs = 30_000
    const workerGeneration = this.compute.workerFactoryGeneration
    const abort = () => controller.abort()
    let timedOut = false
    const expire = () => { if (!controller.signal.aborted) { timedOut = true; controller.abort() } }
    const timer = setTimeout(expire, timeoutMs), subscriptions: Disposable[] = []
    signal?.addEventListener('abort', abort, { once: true })
    if (signal?.aborted) controller.abort()
    const check = () => {
      if (this.disposed) throw new ComputeError('COMPUTE_DISPOSED', '函数预览服务已释放')
      if (timedOut) throw new ComputeError('COMPUTE_TIMEOUT', '函数预览计算超时')
      if (controller.signal.aborted) throw new ComputeError('COMPUTE_CANCELLED', '函数预览已取消')
      if (performance.now() - started >= timeoutMs) { expire(); throw new ComputeError('COMPUTE_TIMEOUT', '函数预览计算超时') }
      if (this.compute.workerFactoryGeneration !== workerGeneration) throw new ComputeError('COMPUTE_STALE_RESULT', '函数预览计算服务已替换')
      registry?.assertCurrent(); source.assertCurrent()
      if (this.compute.workerFactoryGeneration !== workerGeneration) throw new ComputeError('COMPUTE_STALE_RESULT', '函数预览计算服务已替换')
      if (controller.signal.aborted) throw new ComputeError('COMPUTE_CANCELLED', '函数预览已取消')
    }
    this.pending.add(controller)
    try {
      check(); subscriptions.push(source.onInvalidated(abort))
      if (registry) subscriptions.push(registry.onInvalidated(abort))
      const plan = planSheetFunctionPreview(request)
      if (!plan.formulas.length) return { arguments: Object.create(null) }
      const prepared = await waitForPreview(source.prepareExpressions(plan.formulas, check), controller.signal, check); check()
      if (prepared.formulas.length !== plan.formulas.length) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '函数预览准备结果数量不匹配')
      const snapshot = await waitForPreview(encodeFormulaWorkbook(prepared.workbook, this.compute.memoryBudgetBytes, check), controller.signal, check)
      const formulas = await waitForPreview(encodeFormulaValues(prepared.formulas, this.compute.memoryBudgetBytes, check, yieldFormulaHost), controller.signal, check)
      const sheetIndex = prepared.workbook.sheets.findIndex(sheet => sheet.id === source.sheetId)
      if (sheetIndex < 0) throw new ComputeError('COMPUTE_STALE_RESULT', '函数预览工作表已改变')
      const positions = new Uint32Array(prepared.formulas.length * 3)
      for (let index = 0; index < prepared.formulas.length; index++) positions.set([sheetIndex, source.row, source.column], index * 3)
      const maxCalculatedCells = defaultFormulaCalculatedCellBudget(snapshot, undefined, this.compute.memoryBudgetBytes)
      const host = registry?.createHost(prepared.workbook, { userId: source.userId, numberFormatLocale: source.region,
        now: new Date(source.clock.nowMs), randomSeed: source.clock.randomSeed, maxCalculatedCells, maxBytes: this.compute.memoryBudgetBytes,
        checkCurrent: check, canReadRange: source.canReadRange })
      check()
      if (this.owners.get(source.documentId) !== source.owner) this.compute.forgetDocument(source.documentId)
      this.owners.set(source.documentId, source.owner)
      const job = this.compute.submit({ kind: 'formulaBatch', snapshot, positions, formulas, params: { sourceCells: snapshot.values.length,
        previousCells: 0, expressionCount: prepared.formulas.length, maxCalculatedCells, userId: source.userId,
        now: source.clock.nowMs, randomSeed: source.clock.randomSeed, numberFormatLocale: source.region,
        ...(registry ? { customFunctions: registry.descriptors.map(descriptor => ({ ...descriptor })) } : {}),
        ...(plan.argumentPreview ? { argumentPreview: plan.argumentPreview } : {}) } }, {
        documentId: source.documentId, modelRevision: source.modelRevision, ownership: 'transfer', priority: 'interactive',
        signal: controller.signal, timeoutMs: Math.max(1, timeoutMs - (performance.now() - started)),
        ...(host ? { onFormulaFunction: (packet, context) => host.invoke(packet, context.signal) } : {}) })
      const calculated = await waitForPreview(job.promise, controller.signal, check); check()
      if (!this.compute.isCurrent(calculated) || calculated.output.kind !== 'formulaBatch') throw new ComputeError('COMPUTE_STALE_RESULT', '函数预览计算所有者或版本已改变')
      const result = await waitForPreview(decodeSheetFunctionPreview(calculated.output, plan, () => {
        check(); if (!this.compute.isCurrent(calculated)) throw new ComputeError('COMPUTE_STALE_RESULT', '函数预览计算服务已替换')
      }), controller.signal, check)
      check(); return result
    } catch (error) {
      if (timedOut) throw new ComputeError('COMPUTE_TIMEOUT', '函数预览计算超时')
      if (this.compute.workerFactoryGeneration !== workerGeneration) throw new ComputeError('COMPUTE_STALE_RESULT', '函数预览计算服务已替换')
      throw error
    } finally {
      clearTimeout(timer); signal?.removeEventListener('abort', abort)
      for (const subscription of subscriptions) subscription.dispose()
      this.pending.delete(controller)
    }
  }
}

function previewScalar(value: FormulaValue): string {
  return isFormulaError(value) ? value.code : value === null ? '空值' : typeof value === 'boolean' ? value ? 'TRUE' : 'FALSE'
    : typeof value === 'string' ? `"${value.replaceAll('"', '""')}"` : String(value)
}
/** Presentation only; every number and error came from the Worker evaluator. */
export function sheetFunctionPreviewText(result?: SheetFunctionPreviewValue): string {
  if (!result) return '—'
  if (result.kind === 'invalid') return '表达式未完整'
  if (result.kind === 'unevaluated') return '本次未求值'
  if (result.kind === 'binding') return `名称：${String(result.value)}`
  if (result.kind === 'function') return String(result.value)
  const value = result.value
  if (value === undefined) return '—'
  if (value === null || typeof value !== 'object' || value.kind !== 'array') return previewScalar(value).slice(0, 512)
  const text = value.values.slice(0, 32).map(previewScalar).join(', ')
  return `{${text.slice(0, 512)}${result.truncated || value.values.length > 32 || text.length > 512 ? ', …' : ''}} (${result.rows ?? value.rows} × ${result.columns ?? value.columns})`
}
