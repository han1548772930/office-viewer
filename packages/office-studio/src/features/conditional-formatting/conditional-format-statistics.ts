import type { SheetConditionalFormatRule } from '../../domain/model.ts'
import type { ExcelSheetView } from '../../services/excelViewAdapter.ts'
import { parseCellKey } from '../../services/excelViewAdapter.ts'
import type { OfficeComputeClient } from '../../compute/client.ts'
import { ComputeError } from '../../compute/errors.ts'
import type { ComputeMetrics } from '../../compute/protocol.ts'
import { estimateFormulaNumericMemory } from '../../compute/formula-numeric-tasks.ts'
import type { FormulaNumericOperation } from '../../compute/formula-numeric-protocol.ts'
import { conditionalFormatRankCount, conditionalFormatReadsScope, conditionalFormatValueKey,
  type ConditionalFormatScopeReader, type ConditionalFormatScopeValues } from './conditional-formatting.ts'

export interface ConditionalFormatStatisticsOptions {
  documentId: string
  modelRevision: number
  signal: AbortSignal
  assertCurrent(): void
  canViewCell(row: number, column: number): boolean
  compute(): Pick<OfficeComputeClient, 'submit'>
  memoryBudgetBytes?: number
  /** Macro-task boundary; injectable for cancellation/ownership contract tests. */
  yieldTask?: () => Promise<void>
}
export interface ConditionalFormatStatistics {
  read: ConditionalFormatScopeReader
  metrics: {
    scannedCells: number
    packedBytes: number
    retainedBytes: number
    estimatedPeakBytes: number
    tasks: ComputeMetrics[]
  }
}
interface ScopePlan { rules: SheetConditionalFormatRule[]; duplicate: boolean; sorted: boolean; numeric: boolean; average: boolean; percentiles: Set<number> }
const preparationBatch = 2048
const defaultBudget = 64 * 1024 * 1024
const emptyValues: readonly number[] = Object.freeze([])
const yieldToHost = () => new Promise<void>(resolve => setTimeout(resolve, 0))

/** Univer 1.6.3 HighlightCellCalculateUnit.preComputing groups equal keys before
 * paint. Only authorized cells enter the dictionary. Transfer indices to the
 * same cancellable Rust stepper as rank and population summaries. */
export async function prepareConditionalFormatStatistics(sheet: ExcelSheetView,
  options: ConditionalFormatStatisticsOptions): Promise<ConditionalFormatStatistics> {
  const budget = options.memoryBudgetBytes ?? defaultBudget
  if (!Number.isSafeInteger(budget) || budget <= 0) throw new ComputeError('COMPUTE_INVALID_INPUT', '条件格式内存预算无效。')
  const metrics: ConditionalFormatStatistics['metrics'] = {
    scannedCells: 0, packedBytes: 0, retainedBytes: 0, estimatedPeakBytes: 0, tasks: [],
  }
  // Maps/strings use conservative accounting, not a claim about exact VM heap
  // size. The worksheet itself is borrowed; input/output/scratch are budgeted.
  let retained = 0, work = 0
  const check = () => {
    if (options.signal.aborted) throw new ComputeError('COMPUTE_CANCELLED', '条件格式计算已取消。')
    options.assertCurrent()
  }
  const reserve = (extra: number) => {
    const peak = retained + extra
    if (!Number.isSafeInteger(peak) || peak > budget) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '条件格式统计超过内存预算。')
    metrics.estimatedPeakBytes = Math.max(metrics.estimatedPeakBytes, peak)
  }
  const pause = async () => { check(); await (options.yieldTask ?? yieldToHost)(); check() }
  await pause()
  const plans = new Map<string, ScopePlan>()
  for (const rule of sheet.conditionalFormats ?? []) {
    if (++work % preparationBatch === 0) await pause()
    if (!conditionalFormatReadsScope(rule)) continue
    const key = JSON.stringify(rule.ranges)
    reserve(key.length * 2 + 256); retained += key.length * 2 + 256
    let plan = plans.get(key)
    if (!plan) { plan = { rules: [], duplicate: false, sorted: false, numeric: false, average: false, percentiles: new Set() }; plans.set(key, plan) }
    plan.rules.push(rule)
    plan.duplicate ||= rule.type === 'duplicateValues' || rule.type === 'uniqueValues'
      || rule.subType === 'duplicateValues' || rule.subType === 'uniqueValues'
    plan.sorted ||= rule.type === 'top10' || rule.subType === 'rank'
    plan.average ||= rule.type === 'average' || rule.subType === 'average'
    plan.numeric ||= ['average', 'dataBar', 'colorScale', 'iconSet'].includes(rule.type) || rule.subType === 'average'
    const thresholds = rule.type === 'dataBar' ? [rule.config?.min, rule.config?.max]
      : rule.type === 'colorScale' ? rule.config?.thresholds?.map(item => item.value) ?? []
        : rule.type === 'iconSet' ? rule.config?.icons?.slice(0, -1).map(item => item.value) ?? [] : []
    for (const threshold of thresholds) if (threshold?.type === 'percentile' && Number.isFinite(Number(threshold.value))) {
      reserve(48); retained += 48; plan.percentiles.add(Number(threshold.value)); plan.sorted = true
    }
  }
  const scopes = new Map<SheetConditionalFormatRule, ConditionalFormatScopeValues>()
  for (const plan of plans.values()) {
    await pause()
    const ranges = plan.rules[0]!.ranges, counts = new Map<string, number>()
    let numericCount = 0, keyedCount = 0
    const inside = (row: number, column: number) => ranges.some(range => row >= range.startRow && row <= range.endRow
      && column >= range.startCol && column <= range.endCol) && options.canViewCell(row, column)
    for (const key in sheet.cells) {
      if (++work % preparationBatch === 0) await pause()
      if (!Object.hasOwn(sheet.cells, key)) continue
      metrics.scannedCells++
      const position = parseCellKey(key)
      if (!position || !inside(position.row, position.col)) continue
      const value = sheet.cells[key]!.rawValue
      if (typeof value === 'number' && Number.isFinite(value)) {
        numericCount++
      }
      if (plan.duplicate) {
        const valueKey = conditionalFormatValueKey(value)
        if (valueKey !== undefined) {
          keyedCount++
          if (!counts.has(valueKey)) {
            const bytes = 96 + valueKey.length * 2
            reserve(bytes); retained += bytes
            counts.set(valueKey, counts.size)
          }
        }
      }
    }
    if (keyedCount) {
      const params = { operation: 'frequencies' as const, rows: keyedCount, columns: counts.size, rightColumns: 0, constant: false }
      reserve(estimateFormulaNumericMemory(params).estimatedPeakBytes)
      const keys = new Float64Array(keyedCount)
      let offset = 0
      for (const key in sheet.cells) {
        if (++work % preparationBatch === 0) await pause()
        if (!Object.hasOwn(sheet.cells, key)) continue
        metrics.scannedCells++
        const position = parseCellKey(key)
        if (!position || !inside(position.row, position.col)) continue
        const valueKey = conditionalFormatValueKey(sheet.cells[key]!.rawValue)
        if (valueKey === undefined) continue
        const index = counts.get(valueKey)
        if (index === undefined || offset >= keyedCount) throw new ComputeError('COMPUTE_STALE_RESULT', '条件格式来源在准备过程中发生变化。')
        keys[offset++] = index
      }
      check()
      if (offset !== keyedCount) throw new ComputeError('COMPUTE_STALE_RESULT', '条件格式来源在准备过程中发生变化。')
      metrics.packedBytes += keys.byteLength
      const result = await options.compute().submit({ kind: 'formulaNumeric', left: keys, right: new Float64Array(0), params }, {
        documentId: options.documentId, modelRevision: options.modelRevision, signal: options.signal, ownership: 'transfer',
        priority: 'background', memoryBudgetBytes: budget - retained,
      }).promise
      check()
      const output = result.output
      if (result.documentId !== options.documentId || result.modelRevision !== options.modelRevision
        || output.kind !== 'formulaNumeric' || output.status !== 0 || !(output.values instanceof Float64Array) || output.values.length !== counts.size)
        throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '条件格式频次结果与当前来源不一致。')
      let total = 0
      for (const [key, index] of counts) {
        if (++work % preparationBatch === 0) await pause()
        const count = output.values[index]!
        if (!Number.isSafeInteger(count) || count < 1 || count > keyedCount - total)
          throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '条件格式频次无效。')
        total += count
        counts.set(key, count)
      }
      if (total !== keyedCount) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '条件格式频次总数无效。')
      metrics.tasks.push(result.metrics)
    }
    const summary: ConditionalFormatScopeValues = { scoped: emptyValues, numeric: emptyValues, numericCount,
      minimum: Infinity, maximum: -Infinity, average: Number.NaN, standardDeviation: Number.NaN, counts }
    const rankBoundaries = new Map<SheetConditionalFormatRule, number | undefined>()
    if ((plan.sorted || plan.numeric) && numericCount) {
      const params = (operation: FormulaNumericOperation) => ({ operation, rows: numericCount, columns: 0, rightColumns: 0, constant: false })
      reserve(estimateFormulaNumericMemory(params(plan.sorted ? 'sort' : 'moments')).estimatedPeakBytes)
      // One exact allocation, no boxed value array or full worksheet clone.
      let values: Float64Array = new Float64Array(numericCount)
      let offset = 0
      for (const key in sheet.cells) {
        if (++work % preparationBatch === 0) await pause()
        if (!Object.hasOwn(sheet.cells, key)) continue
        metrics.scannedCells++
        const position = parseCellKey(key)
        if (!position || !inside(position.row, position.col)) continue
        const value = sheet.cells[key]!.rawValue
        if (typeof value === 'number' && Number.isFinite(value)) values[offset++] = value
      }
      check()
      if (offset !== numericCount) throw new ComputeError('COMPUTE_STALE_RESULT', '条件格式来源在准备过程中发生变化。')
      const calculate = async (operation: 'sort' | 'moments'): Promise<Float64Array> => {
        reserve(estimateFormulaNumericMemory(params(operation)).estimatedPeakBytes)
        metrics.packedBytes += values.byteLength
        const result = await options.compute().submit({ kind: 'formulaNumeric', left: values, right: new Float64Array(0), params: params(operation) }, {
          documentId: options.documentId, modelRevision: options.modelRevision, signal: options.signal, ownership: 'transfer',
          priority: 'background', memoryBudgetBytes: budget - retained,
        }).promise
        check()
        if (result.documentId !== options.documentId || result.modelRevision !== options.modelRevision
          || result.output.kind !== 'formulaNumeric' || result.output.status !== 0 || result.output.values.length !== (operation === 'sort' ? numericCount : 8)) {
          throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '条件格式统计结果与当前来源不一致。')
        }
        metrics.tasks.push(result.metrics)
        return result.output.values
      }
      if (plan.sorted) {
        values = await calculate('sort')
        summary.minimum = values[0]; summary.maximum = values[numericCount - 1]
        const percentiles = new Map<number, number>()
        for (const amount of plan.percentiles) {
          const position = (numericCount - 1) * Math.max(0, Math.min(100, amount)) / 100
          const lower = Math.floor(position), fraction = position - lower
          percentiles.set(amount, values[lower]! + ((values[lower + 1] ?? values[lower]!) - values[lower]!) * fraction)
        }
        summary.percentiles = percentiles
        for (const rule of plan.rules) {
          if (++work % preparationBatch === 0) await pause()
          if (rule.type !== 'top10' && rule.subType !== 'rank') continue
          const count = Math.min(numericCount, conditionalFormatRankCount(rule, numericCount))
          rankBoundaries.set(rule, values[rule.isBottom ? count - 1 : numericCount - count])
        }
      }
      if (plan.average || !plan.sorted) {
        // Re-transfer the independent sorted output when both summaries are
        // required; never clone or rescan the worksheet for the second task.
        const moments = await calculate('moments')
        if (moments[0] !== numericCount || !Number.isFinite(moments[3]) || !Number.isFinite(moments[4])) {
          throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '条件格式数值摘要无效。')
        }
        summary.average = moments[2]; summary.minimum = moments[3]; summary.maximum = moments[4]
        summary.standardDeviation = Math.sqrt(moments[5]! / numericCount)
      }
      // Only thresholds and duplicate counts escape. The transferable sorted
      // result is released here; render frames never hold the full value block.
    }
    for (const rule of plan.rules) scopes.set(rule, rankBoundaries.has(rule) ? { ...summary, rankBoundary: rankBoundaries.get(rule) } : summary)
  }
  check(); metrics.retainedBytes = retained
  return { read: rule => scopes.get(rule), metrics }
}
