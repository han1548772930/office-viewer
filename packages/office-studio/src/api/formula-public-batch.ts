import type { OfficeStudio } from './office-studio.ts'
import type { Disposable } from './events.ts'
import type { WorkbookModel } from '../domain/model.ts'
import type { IFormulaStringMap, IFormulaExecuteResultMap, IFormulaExecuteResultItem } from './formula-public-contract.ts'
import type { OfficeComputeClient, ComputeClientOptions } from '../compute/client.ts'
import { ComputeError } from '../compute/errors.ts'
import { isRecord } from '../compute/protocol.ts'
import { encodeFormulaWorkbook, yieldFormulaHost } from '../compute/formula-workbook-codec.ts'
import { encodeFormulaValues, decodeFormulaValues } from '../compute/formula-value-buffer.ts'
import { defaultFormulaCalculatedCellBudget } from '../compute/formula-memory-budget.ts'
import { DEFAULT_WASM_TASK_BUDGET } from '../platform/wasm/task-protocol.ts'
import { isFormulaError, type FormulaValue } from '../features/formula/formula-types.ts'
import type { FormulaCustomFunctionSnapshot } from '../features/formula/formula-custom-functions.ts'

interface Expression { sheetIndex: number; row: number; column: number; formula: string; target: IFormulaExecuteResultItem[] }
interface Source { id: string; workbook: WorkbookModel; expressions: Expression[]; check(): void }
const activeServices = new WeakMap<OfficeStudio, FormulaPublicBatchService>()
export function formulaPublicBatchService(studio: OfficeStudio): FormulaPublicBatchService {
  let service = activeServices.get(studio)
  if (!service) { service = new FormulaPublicBatchService(studio); activeServices.set(studio, service) }
  return service
}
function coordinate(key: string, limit: number): number {
  if (!/^(0|[1-9]\d*)$/.test(key) || !Number.isSafeInteger(Number(key)) || Number(key) >= limit) throw new ComputeError('COMPUTE_INVALID_INPUT', '公式字符串批次坐标无效')
  return Number(key)
}
const scalar = (value: FormulaValue) => isFormulaError(value) ? value.code : value
/** Detached formula strings retain their supplied real cell context. The
 * Worker evaluates references without replacing an author cell or history. */
export class FormulaPublicBatchService {
  private readonly compute: OfficeComputeClient
  private readonly memoryBudget: number
  private readonly pending = new Set<AbortController>()
  private readonly subscriptions: Disposable[]
  private disposed = false
  private readonly studio: OfficeStudio;
  constructor(studio: OfficeStudio, options: ComputeClientOptions = {}) {
    this.studio = studio;
    
    this.memoryBudget = options.memoryBudgetBytes ?? DEFAULT_WASM_TASK_BUDGET.maxWorkingBytes
    this.compute = studio.createComputeClient({ ...options, memoryBudgetBytes: this.memoryBudget })
    this.subscriptions = [studio.events.addEvent('WorkbookDisposed', event => this.compute.forgetDocument(event.workbookId)),
      studio.events.addEvent('ContentChanged', event => { if (event.kind === 'workbook') this.compute.setDocumentRevision(event.unitId, event.modelRevision) }),
      studio.events.addEvent('LifeCycleChanged', event => { if (event.stage === 'disposed') this.dispose() })]
  }
  dispose(): void {
    if (this.disposed) return; this.disposed = true
    for (const controller of this.pending) controller.abort()
    this.pending.clear(); this.compute.dispose()
    for (const subscription of this.subscriptions) subscription.dispose()
  }
  async execute(formulas: IFormulaStringMap, timeout = 30_000): Promise<IFormulaExecuteResultMap> {
    if (this.disposed || this.studio.isDisposed) throw new ComputeError('COMPUTE_DISPOSED', '公式字符串批次服务已释放')
    if (!isRecord(formulas) || !Number.isFinite(timeout) || timeout <= 0 || timeout > 2_147_483_647) throw new ComputeError('COMPUTE_INVALID_INPUT', '公式字符串映射或超时无效')
    const started = performance.now(), controller = new AbortController(), result: IFormulaExecuteResultMap = Object.create(null), sources: Source[] = []
    const user = this.studio.currentUserId, region = this.studio.regionalSettings.region.value, registry = this.studio.getFormulaCustomFunctions()
    let expired = false, count = 0, preparationBytes = 0, registration: Disposable | undefined
    const timer = setTimeout(() => { expired = true; controller.abort() }, timeout)
    const check = () => {
      if (this.disposed || this.studio.isDisposed) throw new ComputeError('COMPUTE_DISPOSED', '公式字符串批次服务已释放')
      if (expired || performance.now() - started >= timeout) throw new ComputeError('COMPUTE_TIMEOUT', '公式字符串批次计算超时')
      registry.assertCurrent()
      if (controller.signal.aborted) throw new ComputeError('COMPUTE_CANCELLED', '公式字符串批次计算已取消')
      if (this.studio.currentUserId !== user || this.studio.regionalSettings.region.value !== region) throw new ComputeError('COMPUTE_STALE_RESULT', '公式字符串批次用户或区域已变化')
      for (const source of sources) source.check()
    }
    this.pending.add(controller)
    try {
      registration = registry.onInvalidated(() => controller.abort())
      for (const id of Object.keys(formulas)) {
        check()
        const sheets = formulas[id]
        if (sheets === null || sheets === undefined) continue
        if (!isRecord(sheets) || !id.trim()) throw new ComputeError('COMPUTE_INVALID_INPUT', '公式字符串批次工作簿映射无效')
        const unitResult = result[id] = Object.create(null), workbook = this.studio.getWorkbookModel(id)
        if (!workbook) continue
        const revision = this.studio.getWorkbookRevision(id), savepoint = this.studio.editor.history.captureSavepoint(id), owner = this.studio.editor.history.units[id]
        const source: Source = { id, workbook, expressions: [], check: () => {
          if (!this.studio.getWorkbookModel(id) || this.studio.getWorkbookRevision(id) !== revision || this.studio.editor.history.units[id] !== owner
            || this.studio.editor.history.captureSavepoint(id).generation !== savepoint.generation || this.studio.editor.history.captureSavepoint(id).revision !== savepoint.revision) {
            throw new ComputeError('COMPUTE_STALE_RESULT', '公式字符串批次工作簿或历史已变化')
          }
        } }
        sources.push(source)
        for (const sheetId of Object.keys(sheets)) {
          const matrix = sheets[sheetId]
          if (matrix === null || matrix === undefined) continue
          const sheetIndex = workbook.sheets.findIndex(sheet => sheet.id === sheetId)
          if (sheetIndex < 0) continue
          if (!isRecord(matrix)) throw new ComputeError('COMPUTE_INVALID_INPUT', '公式字符串批次工作表矩阵无效')
          const sheetResult = unitResult[sheetId] = Object.create(null)
          for (const rowKey of Object.keys(matrix)) {
            const row = coordinate(rowKey, 1_048_576), columns = matrix[row], rowResult = sheetResult[row] = Object.create(null)
            if (!isRecord(columns)) throw new ComputeError('COMPUTE_INVALID_INPUT', '公式字符串批次行映射无效')
            for (const columnKey of Object.keys(columns)) {
              const column = coordinate(columnKey, 16_384), strings = columns[column]
              if (!Array.isArray(strings) || strings.length > 1_000_000) throw new ComputeError('COMPUTE_INVALID_INPUT', '公式字符串批次需要公式数组')
              const target: IFormulaExecuteResultItem[] = rowResult[column] = []
              for (const formula of strings) {
                if (typeof formula !== 'string' || formula.length > 1_048_576 || ++count > 1_000_000) throw new ComputeError('COMPUTE_INVALID_INPUT', '公式字符串批次公式或总数量超出预算')
                preparationBytes += formula.length * 2 + 128
                if (preparationBytes > this.memoryBudget / 2) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '公式字符串批次准备超过内存预算')
                source.expressions.push({ sheetIndex, row, column, formula, target })
                if (count % 256 === 0) { await yieldFormulaHost(); check() }
              }
            }
          }
        }
      }
      for (const source of sources) {
        check(); if (!source.expressions.length) continue
        await this.calculate(source, registry, controller.signal, timeout - (performance.now() - started), check)
      }
      check(); return result
    } catch (error) {
      if (expired) throw new ComputeError('COMPUTE_TIMEOUT', '公式字符串批次计算超时')
      throw error
    } finally { clearTimeout(timer); registration?.dispose(); this.pending.delete(controller) }
  }
  private async calculate(source: Source, registry: FormulaCustomFunctionSnapshot, signal: AbortSignal, remaining: number, check: () => void): Promise<void> {
    const snapshot = await encodeFormulaWorkbook(source.workbook.id ? source.workbook : { ...source.workbook, id: source.id }, this.memoryBudget, check)
    const formulas = await encodeFormulaValues(source.expressions.map(expression => expression.formula), this.memoryBudget, check, yieldFormulaHost)
    const positions = new Uint32Array(source.expressions.length * 3)
    for (let index = 0; index < source.expressions.length; index++) {
      const expression = source.expressions[index]!; positions.set([expression.sheetIndex, expression.row, expression.column], index * 3)
      if (index % 4096 === 0) { await yieldFormulaHost(); check() }
    }
    check()
    const maxCalculatedCells = defaultFormulaCalculatedCellBudget(snapshot, undefined, this.memoryBudget), now = new Date(), randomSeed = (Date.now() ^ Math.floor(Math.random() * 0x1_0000_0000)) >>> 0
    const host = registry.createHost(source.workbook, { userId: this.studio.currentUserId, numberFormatLocale: this.studio.regionalSettings.region.value,
      now, randomSeed, maxCalculatedCells, maxBytes: this.memoryBudget, checkCurrent: check })
    const started = performance.now()
    const job = this.compute.submit({ kind: 'formulaBatch', snapshot, positions, formulas, params: { sourceCells: snapshot.values.length, previousCells: 0,
      expressionCount: source.expressions.length, maxCalculatedCells, userId: this.studio.currentUserId, now: now.getTime(), randomSeed,
      numberFormatLocale: this.studio.regionalSettings.region.value, customFunctions: registry.descriptors.map(entry => ({ ...entry })) } }, {
      documentId: source.id, modelRevision: this.studio.getWorkbookRevision(source.id), ownership: 'transfer', priority: 'interactive', signal,
      timeoutMs: Math.max(1, remaining - (performance.now() - started)), onFormulaFunction: (call, context) => host.invoke(call, context.signal) })
    const calculated = await job.promise; check()
    if (calculated.output.kind !== 'formulaBatch') throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '公式字符串批次结果类型不匹配')
    const output = calculated.output, values = await decodeFormulaValues(output.data, check, yieldFormulaHost)
    let consumed = 0
    for (let index = 0; index < source.expressions.length; index++) {
      const expression = source.expressions[index]!, start = output.positions[index * 5]!, rows = output.positions[index * 5 + 1]!, columns = output.positions[index * 5 + 2]!
      const array = output.positions[index * 5 + 3]!, valid = output.positions[index * 5 + 4]!
      if (valid > 1 || array > 1 || valid === 0 && (start !== 0 || rows !== 0 || columns !== 0 || array !== 0)
        || valid === 1 && (start !== consumed || rows < 1 || columns < 1 || rows > 1_048_576 || columns > 16_384
          || start + rows * columns > values.length || array === 0 && rows * columns !== 1)) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '公式字符串批次结果切片无效')
      const value = valid === 0 ? null : rows * columns === 1 ? scalar(values[start]!)
        : Array.from({ length: rows }, (_, row) => values.slice(start + row * columns, start + (row + 1) * columns).map(scalar))
      expression.target.push({ formula: expression.formula, value })
      if (valid) consumed += rows * columns
      if (index % 256 === 0) { await yieldFormulaHost(); check() }
    }
    if (consumed !== values.length) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '公式字符串批次包含未声明结果')
    check()
  }
}
