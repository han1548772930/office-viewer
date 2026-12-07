import { readChartSheet } from '../charts/chart-sheet-model.ts'
import type { CellRange, SheetRangeThemeRule, SpreadsheetSheet, WorkbookModel } from '../../domain/model.ts'
import type { OfficeComputeClient } from '../../compute/client.ts'
import type { ComputeProgress } from '../../compute/protocol.ts'
import { removeDuplicatesMemory, validateRemoveDuplicatesTask } from '../../compute/remove-duplicates-protocol.ts'
import { ComputeError } from '../../compute/errors.ts'
import { createComputeDeadline, type ComputeDeadline } from '../../compute/deadline.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { normalizeSheetCellValueType } from '../../domain/sheet-cell-value.ts'
import { normalizeSheetCellNotes, rebaseSheetCellNote } from '../../domain/sheet-cell-notes.ts'
import { normalizeSheetCommandRange, assertSheetCommandRanges, assertSheetRangesEditable, sheetRangeContainsCell, sheetRangesIntersect,
  subtractSheetCommandRange } from './sheet-range-command.ts'
import type { SheetDataQueryAccess } from './sheet-data-region.ts'
import { resolveSheetCellStyle } from './sheet-style-inheritance.ts'
import { formatSheetValue } from './sheet-number-format.ts'
import { sheetFormulaSpillRanges } from './sheet-formula-spill-protection.ts'
import { translateFormulaReferences, transformFormulaReferencesForStructureEdit } from '../formula/formula-references.ts'
import { rewriteFormulaImportCell } from '../formula/formula-import-context.ts'
import { reanchorSheetDataValidationRule } from '../sheet-validation/validation-formulas.ts'
import { reanchorConditionalFormatRule } from '../conditional-formatting/conditional-format-formulas.ts'
import { compactSheetClipboardRanges } from './sheet-clipboard-changes.ts'
import { refreshAutoFilter } from '../sheet-sort-filter/sort-filter-engine.ts'
import { refreshSheetTableFilter } from '../sheet-tables/sheet-table-filter.ts'

export interface SheetRemoveDuplicatesOptions {
  /** Absolute worksheet column indices; omitted means every column in the resolved range. */
  columns?: readonly number[]
  hasHeader?: boolean
}
export interface SheetRemoveDuplicatesRuntime {
  signal?: AbortSignal
  timeoutMs?: number
  onProgress?: (progress: ComputeProgress) => void
}
export interface SheetRemoveDuplicatesScope {
  range: CellRange
  data: CellRange
  columns: number[]
  hasHeader: boolean
  tableId?: string
}
export interface SheetRemoveDuplicatesPlan extends SheetRemoveDuplicatesScope { retained: Uint32Array; removedCount: number }
export interface SheetRemoveDuplicatesResult { changed: boolean; removedCount: number; remainingCount: number; range: CellRange }
function contains(outer: CellRange, inner: CellRange): boolean {
  return sheetRangeContainsCell(outer, inner.startRow, inner.startCol) && sheetRangeContainsCell(outer, inner.endRow, inner.endCol)
}

/** Table selections always address the complete data body, with headers/totals excluded from keys. */
export function sheetRemoveDuplicatesScope(workbook: WorkbookModel, sheet: SpreadsheetSheet, requested: CellRange,
  options: SheetRemoveDuplicatesOptions = {}): SheetRemoveDuplicatesScope {
  const selection = normalizeSheetCommandRange(requested)
  if (readChartSheet(sheet) || selection.endRow >= (sheet.rowCount ?? 1_048_576) || selection.endCol >= (sheet.columnCount ?? 16_384)) throw new RangeError('删除重复项的选区超出工作表。')
  if (options.hasHeader !== undefined && typeof options.hasHeader !== 'boolean') throw new TypeError('标题行选项必须是布尔值。')
  const tables = (workbook.tables ?? []).filter(table => table.sheetId === sheet.id && sheetRangesIntersect(selection, table.range))
  if (tables.length > 1 || tables.length === 1 && !contains(tables[0]!.range, selection)) throw new RangeError('删除重复项不能跨越多个表格或表格边界。')
  const table = tables[0], range = { ...(table?.range ?? selection) }, hasHeader = table?.showHeaderRow ?? options.hasHeader ?? false
  const data = { ...range, startRow: range.startRow + Number(hasHeader), endRow: range.endRow - Number(table?.showTotalsRow ?? false) }
  if (data.startRow > data.endRow) throw new RangeError('删除重复项需要至少一行数据。')
  const columns = options.columns === undefined ? Array.from({ length: range.endCol - range.startCol + 1 }, (_, i) => range.startCol + i) : [...options.columns]
  if (!columns.length || columns.length > 16_384 || new Set(columns).size !== columns.length
    || columns.some(column => !Number.isSafeInteger(column) || column < range.startCol || column > range.endCol)) throw new RangeError('请至少选择一列，且不能重复或超出数据范围。')
  const movedRange = { ...data, endRow: range.endRow }
  if (sheet.mergedRanges.some(merge => sheetRangesIntersect(merge, movedRange) && (!contains(movedRange, merge) || merge.startRow !== merge.endRow))) throw new RangeError('删除重复项不能拆开跨行或部分选中的合并单元格。')
  if (sheetFormulaSpillRanges(sheet).some(spill => sheetRangesIntersect(spill, data))) throw new RangeError('删除重复项不能重排动态数组，请先调整源公式或将结果转换为值。')
  return { range, data, columns: columns.sort((a, b) => a - b), hasHeader, ...(table ? { tableId: table.id } : {}) }
}

/** ONLYOFFICE compares formatted text, independently of font/color and raw scalar type. */
export function sheetDuplicateDisplayText(workbook: WorkbookModel, sheet: SpreadsheetSheet, row: number, column: number, locale?: string): string {
  const cell = sheet.cells[`${row}:${column}`]
  if (!cell) return ''
  if (cell.value === null) return cell.formula ? cell.display : ''
  const style = resolveSheetCellStyle(sheet, row, column, cell, workbook)
  return formatSheetValue(cell.value, style.numberFormat, workbook.date1904, locale) ?? cell.display ?? String(cell.value)
}
/** ONLYOFFICE hyf compares nonempty cells in the first two rows and suggests a
 * header when any shared column changes scalar type. Call only after read ACL. */
export function suggestSheetDuplicateHeader(sheet: SpreadsheetSheet, range: CellRange): boolean {
  if (range.startRow === range.endRow) return false
  for (let column = range.startCol; column <= range.endCol; column++) {
    const first = sheet.cells[`${range.startRow}:${column}`], second = sheet.cells[`${range.startRow + 1}:${column}`]
    if (!first || !second || first.value === null || first.value === '' || second.value === null || second.value === '') continue
    const type = (cell: typeof first) => normalizeSheetCellValueType(cell.formula ? cell.cachedDataType ?? cell.dataType : cell.dataType) ?? typeof cell.value
    if (type(first) !== type(second)) return true
  }
  return false
}

/** Dictionary encoding is exact (including case, whitespace and surrogate units).
 * Only IDs cross the Worker boundary; Rust returns stable source row offsets. */
export async function planSheetRemoveDuplicates(workbook: WorkbookModel, sheet: SpreadsheetSheet, scope: SheetRemoveDuplicatesScope,
  context: SheetRemoveDuplicatesRuntime & { unitId: string; revision: number; client: OfficeComputeClient; access: SheetDataQueryAccess; locale?: string; deadline?: ComputeDeadline }): Promise<SheetRemoveDuplicatesPlan> {
  const deadline = context.deadline ?? createComputeDeadline(context.timeoutMs)
  const check = () => { context.signal?.throwIfAborted(); deadline.check(); context.access.assertCurrent?.(); deadline.check() }
  const yieldTask = async () => { await new Promise<void>(resolve => setTimeout(resolve, 0)); check() }
  check(); context.access.assertReadable?.(scope.range); check()
  const params = { rowCount: scope.data.endRow - scope.data.startRow + 1, columnCount: scope.columns.length }
  const memory = removeDuplicatesMemory(params)
  // Validate dimensions and budget before allocating any dense key buffer.
  if (params.rowCount * params.columnCount > 16_000_000 || memory.estimatedPeakBytes > context.client.memoryBudgetBytes) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '删除重复项的键列超过当前任务预算。')
  const keys = new Uint32Array(params.rowCount * params.columnCount), dictionary = new Map<string, number>()
  let visited = 0, dictionaryBytes = 0
  for (let row = scope.data.startRow; row <= scope.data.endRow; row++) {
    for (const column of scope.columns) {
      const text = sheetDuplicateDisplayText(workbook, sheet, row, column, context.locale)
      let id = dictionary.get(text)
      if (id === undefined) {
        dictionaryBytes += text.length * 2 + 96
        if (memory.estimatedPeakBytes + dictionaryBytes > context.client.memoryBudgetBytes) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '删除重复项的格式化文本字典超过当前任务预算。')
        id = dictionary.size; dictionary.set(text, id)
      }
      keys[visited++] = id
      if (visited % 4096 === 0) await yieldTask()
    }
  }
  dictionary.clear(); check()
  const task = { kind: 'removeDuplicates' as const, keys, params }
  validateRemoveDuplicatesTask(task)
  const result = await context.client.submit(task, { documentId: context.unitId, modelRevision: context.revision, ownership: 'transfer',
    signal: context.signal, timeoutMs: deadline.remainingMs(), onProgress: context.onProgress, priority: 'interactive' }).promise
  check()
  if (result.output.kind !== 'removeDuplicates' || result.documentId !== context.unitId || result.modelRevision !== context.revision) throw new ComputeError('COMPUTE_STALE_RESULT', '删除重复项的结果不属于当前工作簿版本。')
  return { ...scope, retained: result.output.indices, removedCount: params.rowCount - result.output.indices.length }
}

/** Map only selected cells; rows and cells outside the rectangle keep their identities. */
interface RowRun { start: number; end: number; delta: number }
function rowRuns(destinations: ReadonlyMap<number, number>): RowRun[] {
  const runs: RowRun[] = []
  for (const [source, target] of destinations) {
    const last = runs.at(-1), delta = target - source
    if (last && last.end + 1 === source && last.delta === delta) last.end = source
    else runs.push({ start: source, end: source, delta })
  }
  return runs
}
function mappedRanges(ranges: readonly CellRange[], data: CellRange, runs: readonly RowRun[], work: () => void): CellRange[] {
  const output: CellRange[] = []
  for (const range of ranges) {
    output.push(...subtractSheetCommandRange(range, data))
    if (!sheetRangesIntersect(range, data)) continue
    const startCol = Math.max(range.startCol, data.startCol), endCol = Math.min(range.endCol, data.endCol)
    for (const run of runs) {
      work()
      const start = Math.max(run.start, range.startRow), end = Math.min(run.end, range.endRow)
      if (start > end) continue
      output.push({ startRow: start + run.delta, endRow: end + run.delta, startCol, endCol })
    }
    if (output.length > 100_000) throw new RangeError('删除重复项产生的资源范围超过预算。')
  }
  return compactSheetClipboardRanges(output)
}
function mappedThemes(rules: readonly SheetRangeThemeRule[], data: CellRange, runs: readonly RowRun[], work: () => void): SheetRangeThemeRule[] {
  const result: SheetRangeThemeRule[] = []
  for (const rule of rules) {
    if (!sheetRangesIntersect(rule.range, data)) { result.push(rule); continue }
    const style = rule.styleRange ?? rule.range
    const pieces = subtractSheetCommandRange(rule.range, data).map(range => ({ range, styleRange: { ...style } }))
    for (const run of runs) {
      work()
      const startRow = Math.max(run.start, rule.range.startRow), endRow = Math.min(run.end, rule.range.endRow)
      if (startRow > endRow) continue
      pieces.push({ range: { startRow: startRow + run.delta, endRow: endRow + run.delta,
        startCol: Math.max(rule.range.startCol, data.startCol), endCol: Math.min(rule.range.endCol, data.endCol) },
        styleRange: { ...style, startRow: style.startRow + run.delta, endRow: style.endRow + run.delta } })
    }
    for (const [index, piece] of pieces.entries()) result.push({ ...cloneModel(rule), ...piece, id: index === 0 ? rule.id : `range-theme-${crypto.randomUUID()}` })
    if (result.length > 100_000) throw new RangeError('删除重复项产生的主题片段超过预算。')
  }
  return result
}

/** Runs only against the detached candidate of one content transaction. */
export function applySheetRemoveDuplicates(workbook: WorkbookModel, sheetId: string, plan: SheetRemoveDuplicatesPlan, userId: string): void {
  const sheet = workbook.sheets.find(item => item.id === sheetId)
  if (!sheet) throw new Error('删除重复项的工作表已关闭。')
  assertSheetCommandRanges([plan.range, plan.data]); assertSheetRangesEditable(sheet, [plan.range], userId)
  const count = plan.data.endRow - plan.data.startRow + 1
  if (plan.removedCount !== count - plan.retained.length || !plan.retained.length || plan.retained[0] !== 0) throw new RangeError('删除重复项计划的行数无效。')
  let previous = -1
  const destinations = new Map<number, number>()
  for (const [offset, index] of plan.retained.entries()) {
    if (index <= previous || index >= count) throw new RangeError('删除重复项计划的行顺序无效。')
    previous = index; destinations.set(plan.data.startRow + index, plan.data.startRow + offset)
  }
  if (!plan.removedCount) return
  const table = plan.tableId ? workbook.tables?.find(item => item.id === plan.tableId && item.sheetId === sheetId) : undefined
  if (plan.tableId && !table) throw new Error('删除重复项的结构表已不存在。')
  const totalsRow = table?.showTotalsRow ? table.range.endRow : undefined
  if (totalsRow !== undefined) destinations.set(totalsRow, totalsRow - plan.removedCount)
  const contentRange = totalsRow === undefined ? plan.data : { ...plan.data, endRow: totalsRow }
  const shrinkFooterFormula = (formula: string) => transformFormulaReferencesForStructureEdit(formula, {
    axis: 'row', kind: 'delete', start: plan.data.startRow + plan.retained.length, count: plan.removedCount,
    bandStart: plan.range.startCol, bandEnd: plan.range.endCol,
  }, sheet.name, sheet.name)
  const runs = rowRuns(destinations)
  let resourceWork = 0
  const work = () => { if (++resourceWork > 5_000_000) throw new RangeError('删除重复项的关联资源计算超过当前事务预算。') }
  const cells: SpreadsheetSheet['cells'] = {}
  for (const [key, source] of Object.entries(sheet.cells)) {
    if (!sheetRangeContainsCell(contentRange, source.row, source.col)) { cells[key] = source; continue }
    const destination = destinations.get(source.row)
    if (destination === undefined) continue
    const cell = cloneModel(source)
    cell.row = destination; cell.id = `${destination}:${cell.col}`
    if (cell.formula && destination !== source.row) rewriteFormulaImportCell(cell, source.row === totalsRow
      ? shrinkFooterFormula(cell.formula) : translateFormulaReferences(cell.formula, destination - source.row, 0))
    cells[`${destination}:${cell.col}`] = cell
  }
  sheet.cells = cells
  if (sheet.cellNotes?.some(note => sheetRangeContainsCell(contentRange, note.row, note.col))) {
    sheet.cellNotes = normalizeSheetCellNotes(sheet.cellNotes.flatMap(note => {
      if (!sheetRangeContainsCell(contentRange, note.row, note.col)) return [note]
      const row = destinations.get(note.row)
      return row === undefined ? [] : [rebaseSheetCellNote(note, row, note.col)]
    }))
  }
  if (sheet.cellThreads?.some(thread => sheetRangeContainsCell(contentRange, thread.row, thread.col))) {
    sheet.cellThreads = sheet.cellThreads.flatMap(thread => {
      if (!sheetRangeContainsCell(contentRange, thread.row, thread.col)) return [thread]
      const row = destinations.get(thread.row)
      return row === undefined ? [] : [{ ...thread, row }]
    })
  }
  sheet.mergedRanges = sheet.mergedRanges.flatMap(range => {
    if (!sheetRangesIntersect(range, contentRange)) return [range]
    const row = destinations.get(range.startRow)
    return row === undefined ? [] : [{ ...range, startRow: row, endRow: row }]
  })
  if (sheet.dataValidations) sheet.dataValidations = sheet.dataValidations.flatMap(rule => {
    const ranges = mappedRanges(rule.ranges, contentRange, runs, work)
    return ranges.length ? [reanchorSheetDataValidationRule(rule, ranges)] : []
  })
  if (sheet.conditionalFormats) sheet.conditionalFormats = sheet.conditionalFormats.flatMap(rule => {
    const ranges = mappedRanges(rule.ranges, contentRange, runs, work)
    return ranges.length ? [reanchorConditionalFormatRule(rule, ranges)] : []
  })
  if (sheet.rangeThemeRules) sheet.rangeThemeRules = mappedThemes(sheet.rangeThemeRules, contentRange, runs, work)
  if (table) {
    table.range.endRow -= plan.removedCount
    for (const column of table.columns) if (column.totalsRowFormula) column.totalsRowFormula = shrinkFooterFormula(column.totalsRowFormula)
    // Hidden totals remain author cells, whose virtual row follows the table end.
    for (const source of Object.values(table.totalsRowSource?.columns ?? {})) {
      const cell = source.cell, row = table.range.endRow + 1
      if (cell.formula) {
        rewriteFormulaImportCell(cell, shrinkFooterFormula(cell.formula))
        source.columnFormula = cell.formula
        const column = table.columns[cell.col - table.range.startCol]
        if (column) column.totalsRowFormula = cell.formula
      }
      cell.row = row; cell.id = `${row}:${cell.col}`
    }
    refreshSheetTableFilter(sheet, table, workbook)
  }
  if (sheet.autoFilter && sheetRangesIntersect(sheet.autoFilter.range, plan.data)) refreshAutoFilter(sheet, workbook)
}
