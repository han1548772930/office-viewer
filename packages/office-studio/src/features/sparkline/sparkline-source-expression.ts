import type { WorkbookModel } from '../../domain/model.ts'
import { ComputeError } from '../../compute/errors.ts'
import { createFormulaExpressionSession } from '../formula/formula-engine.ts'
import type { FormulaRecalculationSession } from '../formula/formula-engine.ts'
import type { FormulaValue } from '../formula/formula-types.ts'
import { FormulaIterationPending } from '../formula/formula-iteration.ts'
import { FormulaCustomPending, type FormulaCustomResult } from '../formula/formula-custom-runtime.ts'
import { encodeCustomCall, decodeCustomResult, customCallBytes, customResultBytes } from '../../compute/formula-custom-codec.ts'
import { readFormulaSpillOwner, readFormulaSpill } from '../formula/formula-spill.ts'
import { SparklineSourceAccessDenied, SparklineSourceUnavailable } from './sparkline-source-errors.ts'
import { parseSparklineReference, sparklineCellAddress, sparklineSheetQualifier } from './sparkline-reference.ts'
import type { SparklineExpressionSource, SparklineSourceArea, SparklineSourceSheet, SparklineSourceWorkbook } from './sparkline-source.ts'

export interface SparklineExpressionOptions<S extends SparklineSourceSheet> extends SparklineSourceWorkbook<S> {
  engineBytes?: number
  retainedBytes?: () => number
  onReadArea?: (area: SparklineSourceArea<S>) => void
  userId?: string
  now?: Date
  cooperate?: () => Promise<void>
}
export type SparklineExpressionResolver<S extends SparklineSourceSheet> = ((expression: string, sheet: S, address?: { row: number; column: number }) => SparklineExpressionSource<S> | undefined) & {
  readCell(sheet: S, row: number, column: number): FormulaValue | undefined
  readRanges(): readonly SparklineSourceArea<S>[]
  resumeCustom(pending: FormulaCustomPending): Promise<void>
}

/** Stop waiting for an application callback when its source task is cancelled or expires. */
function awaitSparklineCustom<T>(pending: Promise<T>, check: () => void, signal?: AbortSignal): Promise<T> {
  return new Promise<T>((resolve, reject) => {
    let settled = false, timer: ReturnType<typeof setTimeout> | undefined
    const finish = (result: { value: T } | { error: unknown }) => {
      if (settled) return
      settled = true; if (timer !== undefined) clearTimeout(timer)
      signal?.removeEventListener('abort', abort)
      if ('error' in result) reject(result.error); else resolve(result.value)
    }
    const abort = () => finish({ error: new ComputeError('COMPUTE_CANCELLED', '迷你图自定义来源准备已取消。') })
    const poll = () => {
      if (settled) return
      try { check() } catch (error) { finish({ error }); return }
      timer = setTimeout(poll, 32)
    }
    signal?.addEventListener('abort', abort, { once: true })
    pending.then(value => finish({ value }), error => finish({ error }))
    if (signal?.aborted) abort(); else poll()
  })
}
/** Borrow the existing evaluator without finishing, publishing caches or creating history. */
export function createSparklineExpressionResolver<S extends SparklineSourceSheet>(workbook: WorkbookModel, options: SparklineExpressionOptions<S>):
  SparklineExpressionResolver<S> {
  let session: FormulaRecalculationSession | undefined, failure: unknown
  const reads: SparklineSourceArea<S>[] = []
  const seen = new Set<string>(), budget = options.memoryBudgetBytes ?? 256 * 1024 * 1024
  const engineBytes = options.engineBytes ?? 4096 + workbook.sheets.length * 256
  let readBytes = 0, valueBytes = 0, customBytes = 0, pendingBytes = 0
  const customResults = new Map<string, { functionId: number; result: FormulaCustomResult }>()
  const now = options.now ?? new Date()
  const current = () => {
    if (failure !== undefined) throw failure
    options.customFunctions?.assertCurrent()
    if (options.signal?.aborted) throw new ComputeError('COMPUTE_CANCELLED', '迷你图来源求值已取消。')
    options.assertCurrent?.()
    if (engineBytes + readBytes + valueBytes + customBytes + pendingBytes + (session?.calculatedCells ?? 0) * 48 + (options.retainedBytes?.() ?? 0) > budget) {
      throw new ComputeError('COMPUTE_MEMORY_LIMIT', '迷你图公式来源及真实读取范围超过内存预算。')
    }
  }
  const readPolicy = (source: WorkbookModel['sheets'][number], range: Parameters<NonNullable<SparklineSourceWorkbook<S>['canReadSource']>>[1]) => {
    if (failure !== undefined) return false
    try {
      current()
      const sheet = options.sheets.find(sheet => sheet.id === source.id)
      if (!sheet || options.canReadSource?.(sheet, range) === false) throw new SparklineSourceAccessDenied()
      const key = `${source.id}:${range.startRow}:${range.startCol}:${range.endRow}:${range.endCol}`
      if (!seen.has(key)) {
        seen.add(key); readBytes += 128 + key.length * 2
        const area = { sheet, range: { ...range } }; reads.push(area); options.onReadArea?.(area)
      }
      current(); return true
    } catch (error) { failure = error; return false }
  }
  const maxCalculatedCells = Math.min(1_000_000, Math.max(0, Math.floor((budget - engineBytes - (options.retainedBytes?.() ?? 0)) / 48)))
  const customHost = options.customFunctions?.createHost(workbook, { userId: options.userId, now, maxCalculatedCells, maxBytes: budget,
    checkCurrent: current, canReadRange: readPolicy })
  const evaluator = () => session ??= createFormulaExpressionSession(workbook, { maxCalculatedCells, now, canReadRange: readPolicy,
    customFunctions: options.customFunctions?.descriptors,
    ...(customHost ? { customKernel: (call: FormulaCustomPending['call']) => {
      current(); const cached = customResults.get(call.callKey)
      if (cached?.functionId === call.functionId) return cached.result
      throw new FormulaCustomPending(call)
    } } : {}) })
  const resolve = ((expression: string, host: S, address?: { row: number; column: number }) => {
    current(); valueBytes = 0
    for (const area of reads) if (options.canReadSource?.(area.sheet, area.range, area.unitId) === false) throw new SparklineSourceAccessDenied()
    const cellValues = new Map<string, FormulaValue>(), calculated = new Map<string, FormulaValue>()
    const reference = evaluator().readExpressionReference(expression, host.id, (sheet, row, column, value) => {
      current(); valueBytes += 48
      ;(sheet ? cellValues : calculated).set(`${row}:${column}`, value)
    }, address)
    if (failure !== undefined) throw failure
    current()
    if (reference.kind !== 'reference') {
      if (reference.code === '#GETTING_DATA') throw new FormulaIterationPending()
      return undefined
    }
    const sheet = options.sheets.find(sheet => sheet.id === reference.sheetId), { range } = reference
    if (sheet) {
      const first = sparklineCellAddress(range.startRow, range.startCol), last = sparklineCellAddress(range.endRow, range.endCol)
      const resolved = parseSparklineReference(`${sparklineSheetQualifier(sheet.name)}${first}:${last}`)!
      return { status: 'resolved', sheet, range, reference: resolved, areas: [{ sheet, range }], readRanges: reads, cellValues }
    }
    const rows = range.endRow - range.startRow + 1, columns = range.endCol - range.startCol + 1, values: FormulaValue[] = []
    for (let row = range.startRow; row <= range.endRow; row++) for (let column = range.startCol; column <= range.endCol; column++) {
      values.push(calculated.get(`${row}:${column}`) ?? null)
    }
    return { status: 'calculated', values, rows, columns, areas: [], readRanges: reads }
  }) as SparklineExpressionResolver<S>
  resolve.readRanges = () => reads
  resolve.readCell = (sheet, row, column) => {
    current(); valueBytes = 0
    const authority = workbook.sheets.find(value => value.id === sheet.id)
    if (!authority || !Number.isSafeInteger(row) || row < 0 || row >= 1_048_576 || !Number.isSafeInteger(column) || column < 0 || column >= 16_384) {
      throw new SparklineSourceUnavailable('invalid', 'source-cell-outside-workbook')
    }
    const source = authority.cells[`${row}:${column}`], owner = readFormulaSpillOwner(source)
    if (source?.metadata?.formulaSpillOwner !== undefined) {
      const anchor = owner && authority.cells[`${owner.row}:${owner.column}`], footprint = readFormulaSpill(anchor)
      if (!owner || owner.sheetId !== sheet.id || owner.row + owner.rowOffset !== row || owner.column + owner.columnOffset !== column
        || !anchor?.formula || !footprint || owner.rowOffset >= footprint.rows || owner.columnOffset >= footprint.columns
        || owner.row + footprint.rows > 1_048_576 || owner.column + footprint.columns > 16_384) {
        throw new SparklineSourceUnavailable('invalid', 'spill-owner-footprint-invalid')
      }
    }
    let value: FormulaValue = null
    // A reference read evaluates real cells, spill children and newly spilled blanks through one authority.
    const reference = evaluator().readExpressionReference(sparklineCellAddress(row, column), sheet.id, (actual, readRow, readColumn, result) => {
      if (!actual || actual.id !== sheet.id || readRow !== row || readColumn !== column) {
        failure = new SparklineSourceUnavailable('invalid', 'source-cell-reference-mismatch'); throw failure
      }
      value = result
    }, { row, column })
    if (failure !== undefined) throw failure
    if (reference.kind !== 'reference') {
      if (reference.code === '#GETTING_DATA') throw new FormulaIterationPending()
      return reference
    }
    if (reference.sheetId !== sheet.id || reference.range.startRow !== row || reference.range.endRow !== row
      || reference.range.startCol !== column || reference.range.endCol !== column) throw new SparklineSourceUnavailable('invalid', 'source-cell-reference-mismatch')
    current()
    return value
  }
  resolve.resumeCustom = async pending => {
    current()
    if (!customHost) throw new SparklineSourceUnavailable('unresolved', 'custom-function-host-unavailable')
    const cooperate = options.cooperate ?? (() => new Promise<void>(done => setTimeout(done, 0)))
    const remaining = () => Math.max(0, budget - engineBytes - readBytes - customBytes - (session?.calculatedCells ?? 0) * 48 - (options.retainedBytes?.() ?? 0))
    const call = await encodeCustomCall(pending.call, remaining(), current, cooperate)
    pendingBytes = customCallBytes(call); current()
    try {
      const packet = await awaitSparklineCustom(customHost.invoke(call, options.signal), current, options.signal)
      pendingBytes += customResultBytes(packet); current()
      const result = await decodeCustomResult(packet, remaining(), current, cooperate)
      const previous = customResults.get(pending.call.callKey)
      if (!previous) customBytes += 128 + pending.call.callKey.length * 2 + (result !== null && typeof result === 'object' && result.kind === 'array' ? result.values.length * 16 : 16)
      customResults.set(pending.call.callKey, { functionId: pending.call.functionId, result }); current()
      if (failure !== undefined) throw failure
    } finally { pendingBytes = 0 }
  }
  return resolve
}
