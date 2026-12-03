import type { CellRange, SpreadsheetCell, SpreadsheetSheet, WorkbookModel } from '../../domain/model.ts'
import { mergeSheetAxisIntervals, type SheetAxisInterval } from '../../domain/sheet-axis-structure.ts'
import { equivalentModelData } from '../../platform/commands/model-equivalence.ts'
import { sheetAxisViewHiddenSpans } from '../sheet-workbench/sheet-row-visibility.ts'
import type { SparklineGroupInfo } from './sparkline-model.ts'
import { parseSparklineReference } from './sparkline-reference.ts'
import { resolveSparklineSource, sparklineSourceReadAreas, type SparklineSourceResolution, type SparklineSourceInput } from './sparkline-source.ts'
import { readSparklineDateAxis } from './sparkline-date-axis.ts'
import { FormulaIterationPending } from '../formula/formula-iteration.ts'
import { FormulaCustomPending } from '../formula/formula-custom-runtime.ts'

interface SourceChanges {
  rows: number[]
  columnsByRow: Map<number, number[]>
  beforeRows: SheetAxisInterval[]
  afterRows: SheetAxisInterval[]
  beforeColumns: SheetAxisInterval[]
  afterColumns: SheetAxisInterval[]
}

function sampleInput(cell: SpreadsheetCell | undefined): object {
  return { value: cell?.value ?? null, formula: cell?.formula ?? null, dataType: cell?.dataType,
    cachedDataType: cell?.formula ? cell.cachedDataType : undefined,
    cachedDisplay: cell?.formula && cell.value === null ? cell.display : undefined }
}
function visibility(sheet: SpreadsheetSheet, axis: 'row' | 'column'): SheetAxisInterval[] {
  const points = axis === 'row' ? [...(sheet.hiddenRows ?? []), ...(sheet.autoFilter?.filteredRows ?? [])] : sheet.hiddenColumns ?? []
  return mergeSheetAxisIntervals([
    ...sheetAxisViewHiddenSpans(sheet, axis).map(({ start, end }) => ({ start, end })),
    ...points.map(index => ({ start: index, end: index })),
  ])
}
function changes(before: SpreadsheetSheet, after: SpreadsheetSheet): SourceChanges {
  const columnsByRow = new Map<number, number[]>()
  const add = (cell: SpreadsheetCell): void => { const columns = columnsByRow.get(cell.row) ?? []; columns.push(cell.col); columnsByRow.set(cell.row, columns) }
  for (const [key, cell] of Object.entries(before.cells)) if (!equivalentModelData(sampleInput(cell), sampleInput(after.cells[key]))) add(cell)
  for (const [key, cell] of Object.entries(after.cells)) if (!Object.hasOwn(before.cells, key) && !equivalentModelData(sampleInput(undefined), sampleInput(cell))) add(cell)
  for (const columns of columnsByRow.values()) columns.sort((a, b) => a - b)
  return { rows: [...columnsByRow.keys()].sort((a, b) => a - b), columnsByRow,
    beforeRows: visibility(before, 'row'), afterRows: visibility(after, 'row'),
    beforeColumns: visibility(before, 'column'), afterColumns: visibility(after, 'column') }
}
function lowerBound(values: readonly number[], minimum: number): number {
  let start = 0, end = values.length
  while (start < end) { const middle = (start + end) >>> 1; if (values[middle]! < minimum) start = middle + 1; else end = middle }
  return start
}
function changedValues(delta: SourceChanges, range: CellRange): boolean {
  for (let index = lowerBound(delta.rows, range.startRow); index < delta.rows.length && delta.rows[index]! <= range.endRow; index++) {
    const columns = delta.columnsByRow.get(delta.rows[index]!)!
    const column = columns[lowerBound(columns, range.startCol)]
    if (column !== undefined && column <= range.endCol) return true
  }
  return false
}
function clip(intervals: readonly SheetAxisInterval[], start: number, end: number): SheetAxisInterval[] {
  const result: SheetAxisInterval[] = []
  for (const interval of intervals) {
    if (interval.end < start) continue
    if (interval.start > end) break
    result.push({ start: Math.max(start, interval.start), end: Math.min(end, interval.end) })
  }
  return result
}
/** One sparse delta per source sheet; never enumerate every cell in an A1 range. */
export function createSparklineSourceChangeDetector(before: WorkbookModel, after: WorkbookModel): (hostSheetId: string, group: SparklineGroupInfo) => boolean {
  const cache = new Map<string, SourceChanges>()
  const ready = (source: SparklineSourceResolution<SpreadsheetSheet>) => source.status === 'resolved' || source.status === 'calculated'
  const changedSource = (oldSource: SparklineSourceResolution<SpreadsheetSheet>, source: SparklineSourceResolution<SpreadsheetSheet>, hidden: boolean) => {
    if (oldSource.status !== source.status) return true
    if (!ready(oldSource) || !ready(source)) {
      if ((oldSource.status === 'broken' || oldSource.status === 'unresolved') && (source.status === 'broken' || source.status === 'unresolved')) {
        if (oldSource.reason !== source.reason) return true
        return source.status === 'unresolved' && !equivalentModelData(before.metadata, after.metadata)
      }
      return false
    }
    if (oldSource.status === 'calculated' && source.status === 'calculated'
      && (oldSource.rows !== source.rows || oldSource.columns !== source.columns || !equivalentModelData(oldSource.values, source.values))) return true
    const previousAreas = sparklineSourceReadAreas(oldSource), areas = sparklineSourceReadAreas(source)
    const signature = (value: typeof areas) => value.map(area => ({ unitId: area.unitId, sheetId: area.sheet.id, range: area.range }))
    if (!equivalentModelData(signature(previousAreas), signature(areas))) return true
    return areas.some((area, index) => {
      const previous = previousAreas[index]!.sheet, next = area.sheet
      let delta = cache.get(next.id)
      if (!delta) { delta = changes(previous, next); cache.set(next.id, delta) }
      const { range } = area
      return changedValues(delta, range) || !hidden && (
        !equivalentModelData(clip(delta.beforeRows, range.startRow, range.endRow), clip(delta.afterRows, range.startRow, range.endRow))
        || !equivalentModelData(clip(delta.beforeColumns, range.startCol, range.endCol), clip(delta.afterColumns, range.startCol, range.endCol)))
    })
  }
  return (hostSheetId, group) => group.sourceRanges.some((sourceRange, index) => {
    const oldHost = before.sheets.find(sheet => sheet.id === hostSheetId), host = after.sheets.find(sheet => sheet.id === hostSheetId)
    if (!oldHost || !host) return oldHost !== host
    const member = group.members[index], target = member && parseSparklineReference(member.address), key = target ? `${target.range.startRow}:${target.range.startCol}` : ''
    const previousSpec = oldHost.cells[key]?.sparkline, spec = host.cells[key]?.sparkline
    const previousInput: SparklineSourceInput = { sourceRange, sourceReference: previousSpec?.sourceReference, targetRange: member?.address }
    const input: SparklineSourceInput = { sourceRange, sourceReference: spec?.sourceReference, targetRange: member?.address }
    try {
      if (changedSource(resolveSparklineSource(previousInput, oldHost, before), resolveSparklineSource(input, host, after), group.settings.containHiddenCells)) return true
      const previousDate = previousSpec && readSparklineDateAxis(previousSpec), date = spec && readSparklineDateAxis(spec)
      if (previousDate?.source !== date?.source) return true
      return Boolean(previousDate && date && changedSource(resolveSparklineSource(previousDate.source, oldHost, before),
        resolveSparklineSource(date.source, host, after), group.settings.containHiddenCells))
    } catch (error) {
      // A pending evaluator invalidates render data; events never synchronously complete its async work.
      if (error instanceof FormulaIterationPending || error instanceof FormulaCustomPending) return true
      throw error
    }
  })
}
