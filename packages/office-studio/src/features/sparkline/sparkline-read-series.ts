import type { SparklineSpec } from '../../domain/model.ts'
import type { ExcelSheetView } from '../../services/excelViewAdapter.ts'
import type { FormulaValue } from '../formula/formula-types.ts'
import type { SparklineRenderContext } from './sparkline-render.ts'
import type { SparklineExternalWorkbook, SparklinePreparedSamples } from './sparkline-compute-types.ts'
import { resolveSparklineSource, sparklineResolvedAreas, sparklineSourceReadAreas, type SparklineSourceResolution } from './sparkline-source.ts'
import { sparklineCellAddress } from './sparkline-reference.ts'
import { resolveSparklineSettings } from './sparkline-model.ts'
import { readSparklineSample, sparklineSourceHidden } from './sparkline-sample-input.ts'
import { readSparklineDateAxis, sparklineDateValue, sparklineDatePosition } from './sparkline-date-axis.ts'
import { sparklineSourceWorkload } from './sparkline-samples-service.ts'
import { SPARKLINE_SAMPLES_LIMITS } from '../../compute/sparkline-samples-protocol.ts'

type Ready = Extract<SparklineSourceResolution<ExcelSheetView>, { status: 'resolved' | 'calculated' }>
function* points(source: Ready): Generator<{ sheet?: ExcelSheetView; row: number; column: number; value?: FormulaValue; unitId?: string }> {
  if (source.status === 'calculated') {
    for (let row = 0; row < source.rows; row++) for (let column = 0; column < source.columns; column++) yield { row, column, value: source.values[row * source.columns + column] ?? null }
  } else for (const area of sparklineResolvedAreas(source)) {
    for (let row = area.range.startRow; row <= area.range.endRow; row++) for (let column = area.range.startCol; column <= area.range.endCol; column++) {
      yield { sheet: area.sheet, row, column, value: source.cellValues?.get(`${row}:${column}`), unitId: area.unitId }
    }
  }
}
/** Complete small reads and prepared Worker reads share one footprint policy. */
export function readSparklineSeries(spec: SparklineSpec, sheet: ExcelSheetView, context: SparklineRenderContext): SparklinePreparedSamples | undefined {
  const prepared = context.preparedSamples?.get(spec) ?? context.seriesCache?.get(spec)
  if (prepared) {
    if (prepared.sourceStatus && prepared.sourceStatus !== 'ready') return undefined
    let allowed = context.sourceReadCache?.get(prepared.sources)
    if (allowed === undefined) {
      allowed = prepared.sources.every(area => context.canReadSource?.(area.sheet, area.range, area.unitId) !== false)
      context.sourceReadCache?.set(prepared.sources, allowed)
    }
    return allowed ? prepared : undefined
  }
  if (context.suppressUnprepared) return undefined
  const workbook = { sheets: context.sheets ?? [sheet], metadata: context.metadata, tables: context.tables ?? context.formulaWorkbook?.tables ?? sheet.tables,
    formulaWorkbook: context.formulaWorkbook, customFunctions: context.customFunctions, userId: context.userId,
    externalWorkbooks: context.externalWorkbooks, canReadSource: context.canReadSource }
  if (context.suppressUnpreparedHeavy && sparklineSourceWorkload(workbook, sheet.id, spec) >= SPARKLINE_SAMPLES_LIMITS.workerThreshold) return undefined
  const source = resolveSparklineSource(spec, sheet, workbook)
  if (source.status !== 'resolved' && source.status !== 'calculated') return undefined
  const dateAxis = readSparklineDateAxis(spec), dates = dateAxis ? resolveSparklineSource(dateAxis.source, sheet, workbook) : undefined
  if (dateAxis && dates?.status !== 'resolved' && dates?.status !== 'calculated') return undefined
  const sources = [...sparklineSourceReadAreas(source), ...(dates ? sparklineSourceReadAreas(dates) : [])]
  if (sources.some(area => context.canReadSource?.(area.sheet, area.range, area.unitId) === false)) return undefined
  const settings = resolveSparklineSettings(spec), date1904 = context.formulaWorkbook?.date1904 ?? context.metadata?.date1904 === true
  const dateSystems = new Map<string, boolean>()
  const pending = [...context.externalWorkbooks ?? []], visited = new Set<SparklineExternalWorkbook>()
  while (pending.length) {
    const book = pending.pop()!
    if (visited.has(book)) continue
    if (visited.size >= 4096) return undefined
    visited.add(book)
    dateSystems.set(book.unitId, book.formulaWorkbook?.date1904 ?? book.metadata?.date1904 === true)
    pending.push(...book.externalWorkbooks ?? [])
  }
  const dateSystem = (unitId: string | undefined) => unitId ? dateSystems.get(unitId) ?? date1904 : date1904
  const datePoints = dates && (dates.status === 'resolved' || dates.status === 'calculated') ? [...points(dates)].map(point =>
    sparklineDateValue(point.sheet?.cells[sparklineCellAddress(point.row, point.column)], dateSystem(point.unitId), point.value)) : undefined
  const samples: SparklinePreparedSamples['samples'] = [], positions: number[] = [], indices: number[] = []
  let sourceCount = 0, minDate = Infinity, maxDate = -Infinity, min = Infinity, max = -Infinity, numericCount = 0
  for (const point of points(source)) {
    const index = sourceCount++
    if (!settings.containHiddenCells && point.sheet && sparklineSourceHidden(point.sheet, point.row, point.column)) continue
    const date = datePoints?.[index]
    if (datePoints && (date === null || date === undefined)) continue
    const value = readSparklineSample(point.sheet?.cells[sparklineCellAddress(point.row, point.column)], settings, point.value, dateSystem(point.unitId))
    samples.push(value); indices.push(index)
    if (date !== null && date !== undefined) { positions.push(date); minDate = Math.min(minDate, date); maxDate = Math.max(maxDate, date) }
    if (typeof value === 'number') { min = Math.min(min, value); max = Math.max(max, value); numericCount++ }
  }
  if (datePoints && datePoints.length !== sourceCount) return undefined
  const x = Float64Array.from(samples, (_, index) => datePoints ? sparklineDatePosition(positions[index]!, minDate, maxDate) : samples.length === 1 ? .5 : index / (samples.length - 1))
  const flags = new Uint8Array(samples.length)
  if (settings.type === 'pie') { let ordinal = 0; samples.forEach((value, index) => { if (typeof value === 'number' && value !== 0) flags[index] = (ordinal++ % 8) * 4 }) }
  const result: SparklinePreparedSamples = { sourceStatus: 'ready', samples, x, indices: Uint32Array.from(indices), flags,
    extrema: min === Infinity ? undefined : { min, max }, sampleCount: samples.length, numericCount, pieTotal: null, dateAxis: Boolean(dateAxis), sources }
  ;(context.seriesCache ??= new Map()).set(spec, result)
  context.sampleCache?.set(spec, samples)
  return result
}
