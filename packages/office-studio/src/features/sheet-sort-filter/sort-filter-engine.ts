import { sheetTableRecordValue } from '../sheet-tables/sheet-table-record-value.ts'
import { planSortedDrawings } from './sheet-sort-drawings.ts'
import { assertNativeSheetOperation, nativeRangeHasLocked, authorizeNativeAxisPlan } from '../sheet-protection/sheet-native-capabilities.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { fixedFormulaRange } from '../formula/formula-fixed-array.ts'
import { formulaSpillRange, readFormulaSpill, readFormulaSpillOwner } from '../formula/formula-spill.ts'
import { rewriteFormulaImportCell } from '../formula/formula-import-context.ts'
import { rebaseSheetCellNote } from '../../domain/sheet-cell-notes.ts'
import type { CellRange, CellScalar, SpreadsheetCell, SpreadsheetSheet, SheetAutoFilter, SheetFilterCriteria, SheetFilterConditionOperator, SheetConditionFilter, WorkbookModel,
  SheetSortCriterion } from '../../domain/model'
import { sheetColumnWidth, sheetRowHeight, sheetAxisSpanAt } from '../../domain/sheet-axis.ts'
import { compilePivotRecordSelection, normalizePivotRecordSelection } from '../pivot/services/pivot-filter-predicate.ts'
import { sheetCellRecordValue } from '../sheet-workbench/sheet-record-value.ts'
import { getSheetOutlineHiddenSpans } from '../sheet-outline/sheet-outline.ts'
import { normalizeSheetSortPredicate, sheetSortLevelKey } from './sheet-sort-predicate.ts'
import { canonicalSheetFilterColor, createSheetFilterColorReader, createSheetSortColorReader } from './sheet-filter-colors.ts'
import { sheetFilterColumnEntries, type SheetFilterDataRows } from './sheet-filter-column.ts'
import { compileSheetFilterWildcard } from './sheet-filter-wildcard.ts'
import { sheetTableFilterText } from './sheet-filter-table-text.ts'
import { compileSheetTableCondition, normalizeSheetTableConditionInfo } from '../sheet-tables/sheet-table-condition.ts'
export { canonicalSheetFilterColor } from './sheet-filter-colors.ts'
export type { SheetSortDirection, SheetSortCriterion, SheetFilterConditionOperator, SheetValueFilter, SheetConditionFilter,
  SheetFilterCriteria, SheetAutoFilter } from '../../domain/model.ts'
type FilteredSpreadsheetSheet = SpreadsheetSheet & { autoFilter?: SheetAutoFilter }

export interface SortRangeOptions {
  hasHeader?: boolean
  locale?: string
  caseSensitive?: boolean
  /** Left-to-right moves columns, and criterion.column then denotes the key row. */
  orientation?: 'topToBottom' | 'leftToRight'
}
export type FormulaReferenceTranslator = (formula: string, rowDelta: number, columnDelta: number) => string
export interface NumericSortColumnData {
  rowCount: number
  columns: Array<Array<number | null | undefined>>
  directions: Array<'ascending' | 'descending'>
  destinationOffsets: number[]
}

export function normalizeAutoFilterRange(range: CellRange, sheet: FilteredSpreadsheetSheet): CellRange {
  validateRange(range)
  if (range.endRow >= getRowCount(sheet) || range.endCol >= getColumnCount(sheet)) throw new RangeError('Auto-filter range exceeds worksheet bounds')
  if (range.startRow === range.endRow) throw new RangeError('Auto-filter requires a header and at least one data row')
  if (range.startCol < 0 || range.startRow < 0) throw new RangeError('Auto-filter range must start at worksheet origin or later')
  return { ...range }
}

export function setAutoFilter(sheet: FilteredSpreadsheetSheet, range: CellRange | null, workbook?: WorkbookModel): void {
  if (sheet.nativeProtection?.flags.sheet === true) throw new Error('保护期间只能使用现有筛选，不能添加或删除筛选区域。')
  if (range === null) { sheet.autoFilter = undefined; return }
  const normalized = normalizeAutoFilterRange(range, sheet)
  const previous = sheet.autoFilter
  const columns = previous && sameRange(previous.range, normalized) ? previous.columns : {}
  sheet.autoFilter = { range: normalized, columns: cloneCriteria(columns), filteredRows: [] }
  refreshAutoFilter(sheet, workbook)
}

export function setFilterCriteria(sheet: FilteredSpreadsheetSheet, column: number, criteria: SheetFilterCriteria | null, workbook?: WorkbookModel): void {
  assertNativeSheetOperation(sheet, 'autoFilter')
  const filter = sheet.autoFilter
  if (!filter) throw new Error('Create an auto-filter before setting column criteria')
  if (!Number.isInteger(column) || column < filter.range.startCol || column > filter.range.endCol) throw new RangeError('Filter column must be inside the auto-filter range')
  if (criteria === null) delete filter.columns[column]
  else filter.columns[column] = normalizeCriteria(criteria)
  refreshAutoFilter(sheet, workbook)
}

/** Derive source UI state with the same native cell/error and condition semantics as row filtering. */
export function compileSheetCellFilterCriteria(criteria: SheetFilterCriteria, context?: { sheet: SpreadsheetSheet; workbook?: WorkbookModel;
  range?: CellRange; column?: number; dataRows?: SheetFilterDataRows; now?: number }): (cell: SpreadsheetCell | undefined, row?: number, column?: number) => boolean {
  const normalized = normalizeCriteria(criteria)
  if (normalized.kind === 'tableCondition') {
    if (!context?.range || context.column === undefined) throw new TypeError('表格条件需要所属数据区和完整列上下文。')
    return compileSheetTableCondition(normalized.filterInfo, { ...context, range: context.range, column: context.column })
  }
  if (normalized.kind === 'values' && normalized.comparison === 'tableText') {
    const selected = new Set(normalized.selectedItems)
    return cell => selected.has(sheetTableFilterText(cell)) !== (normalized.selectionMode === 'exclude')
  }
  if (normalized.kind === 'color') {
    const fills = normalized.cellFillColors && new Set(normalized.cellFillColors.map(color => color === null ? null : canonicalSheetFilterColor(color)))
    const text = normalized.cellTextColors && new Set(normalized.cellTextColors.map(canonicalSheetFilterColor))
    const colors = context && createSheetFilterColorReader(context.sheet, context.workbook)
    return (cell, row, column) => {
      const resolved = colors?.(cell?.row ?? row ?? 0, cell?.col ?? column ?? 0, cell)
      if (fills) return fills.has(resolved ? resolved.fill : cell?.style.fill == null ? null : canonicalSheetFilterColor(cell.style.fill))
      return text?.has(resolved?.text ?? canonicalSheetFilterColor(cell?.style.font.color ?? '#000000')) ?? false
    }
  }
  if (normalized.kind === 'values' && normalized.recordSelection) {
    const matches = compilePivotRecordSelection(normalized.recordSelection)
    if (context?.dataRows) return cell => matches(cell?.value ?? null,
      sheetTableRecordValue(context.sheet, cell, context.workbook, normalized.recordDate1904))
    return cell => matches(cell?.value ?? null, sheetCellRecordValue(cell, normalized.recordDate1904))
  }
  if (normalized.kind === 'values') {
    return cell => {
      const value = readCellValue(cell)
      return normalized.selectedItems.some(item => sameFilterValue(value, item)) !== (normalized.selectionMode === 'exclude')
    }
  }
  if (normalized.kind === 'compound') {
    const predicates = normalized.conditions.map(compileCondition)
    return cell => {
      const value = readCellValue(cell)
      return normalized.join === 'and' ? predicates.every(matches => matches(value)) : predicates.some(matches => matches(value))
    }
  }
  const matches = compileCondition(normalized)
  return cell => matches(readCellValue(cell))
}

export function clearFilter(sheet: FilteredSpreadsheetSheet, column?: number, workbook?: WorkbookModel): void {
  assertNativeSheetOperation(sheet, 'autoFilter')
  const filter = sheet.autoFilter
  if (!filter) return
  if (column === undefined) filter.columns = {}
  else {
    if (!Number.isInteger(column) || column < filter.range.startCol || column > filter.range.endCol) throw new RangeError('Filter column must be inside the auto-filter range')
    delete filter.columns[column]
  }
  refreshAutoFilter(sheet, workbook)
}

export function refreshAutoFilter(sheet: FilteredSpreadsheetSheet, workbook?: WorkbookModel): number[] {
  const filter = sheet.autoFilter
  if (!filter) return []
  normalizeAutoFilterRange(filter.range, sheet)
  const hidden = new Set<number>()
  for (const [column, criteria] of Object.entries(filter.columns)) {
    for (const row of sheetFilterColumnHiddenRows(sheet, filter.range, Number(column), criteria, workbook)) hidden.add(row)
  }
  filter.filteredRows = [...hidden].sort((left, right) => left - right)
  return [...filter.filteredRows]
}

/** Compute one column independently; unioning columns preserves merged group failures and other hide reasons. */
export function sheetFilterColumnHiddenRows(sheet: SpreadsheetSheet, range: CellRange, column: number, criteria: SheetFilterCriteria, workbook?: WorkbookModel,
  dataRows?: SheetFilterDataRows, now?: number): Set<number> {
  const matches = compileSheetCellFilterCriteria(criteria, { sheet, workbook, range, column, dataRows, now }), hidden = new Set<number>()
  for (const entry of sheetFilterColumnEntries(sheet, range, column, false, dataRows)) {
    if (matches(entry.cell, entry.row, entry.column)) continue
    for (let offset = 0; offset < entry.rowSpan; offset++) hidden.add(entry.row + offset)
  }
  return hidden
}

function schedule(range: CellRange, options: SortRangeOptions) {
  if (options.orientation !== undefined && options.orientation !== 'topToBottom' && options.orientation !== 'leftToRight') {
    throw new TypeError('Invalid sort orientation')
  }
  const horizontal = options.orientation === 'leftToRight'
  const first = (horizontal ? range.startCol : range.startRow) + (options.hasHeader ? 1 : 0)
  const last = horizontal ? range.endCol : range.endRow
  const firstKey = horizontal ? range.startRow : range.startCol
  const lastKey = horizontal ? range.endRow : range.endCol
  const point = (axis: number, key: number) => horizontal ? [key, axis] as const : [axis, key] as const
  return { horizontal, first, last, firstKey, lastKey, point, count: Math.max(0, last - first + 1),
    bounds: horizontal ? { ...range, startCol: first } : { ...range, startRow: first } }
}

export function sheetSortSliceCount(range: CellRange, options: SortRangeOptions = {}): number {
  return schedule(range, options).count
}

function validateKeys(keys: readonly SheetSortCriterion[], axis: ReturnType<typeof schedule>): void {
  if (!keys.length || keys.length > 64) throw new TypeError('Sort requires between one and 64 keys')
  const seen = new Set<string>()
  for (const key of keys) {
    const predicate = sheetSortLevelKey(key.column, normalizeSheetSortPredicate(key.by))
    if (!Number.isSafeInteger(key.column) || key.column < axis.firstKey || key.column > axis.lastKey || seen.has(predicate)) {
      throw new RangeError('Sort keys must be distinct and within the sorted range')
    }
    if (key.direction !== 'ascending' && key.direction !== 'descending') throw new TypeError('Invalid sort direction')
    seen.add(predicate)
  }
}

export function sortRange(sheet: FilteredSpreadsheetSheet, range: CellRange, criteria: readonly SheetSortCriterion[], order?: readonly number[], options: SortRangeOptions = {}, translateFormula?: FormulaReferenceTranslator, workbook?: WorkbookModel, scope: 'worksheet' | 'table' = 'worksheet'): void {
  assertNativeSheetOperation(sheet, 'sort')
  if (sheet.nativeProtection?.flags.sheet === true && (!workbook || nativeRangeHasLocked(workbook, sheet, range))) throw new Error('The sort range contains protected cells.')
  validateRange(range)
  if (range.endRow >= getRowCount(sheet) || range.endCol >= getColumnCount(sheet)) throw new RangeError('Sort range exceeds worksheet bounds')
  const axis = schedule(range, options)
  validateKeys(criteria, axis)
  if (!axis.count) throw new RangeError('The sort range does not include data')
  if (order && !isPermutation(order, axis.count)) throw new RangeError('Sort result indices must be a permutation of the data')
  if (sheet.mergedRanges.some(merged => rangesIntersect(range, merged))) throw new Error('Sort range cannot intersect merged cells')
  if (axis.horizontal && workbook?.tables?.some(table => table.sheetId === sheet.id && rangesIntersect(range, table.range))) {
    throw new Error('Left-to-right sorting cannot reorder structured table columns.')
  }
  const orderedIndices = order ? [...order] : getSortedRowOrder(sheet, range, criteria, options, workbook)
  const destinations = new Uint32Array(axis.count)
  orderedIndices.forEach((source, destination) => { destinations[source] = axis.first + destination })
  const arrayOwners = new Map<string, [number, number]>()
  for (const cell of Object.values(sheet.cells)) {
    const fixed = fixedFormulaRange(cell, cell.row, cell.col), spill = readFormulaSpill(cell)
    const footprint = fixed ?? (spill && formulaSpillRange({ row: cell.row, column: cell.col }, spill))
    if (!footprint || !rangesIntersect(footprint, axis.bounds)) continue
    if (footprint.startRow < axis.bounds.startRow || footprint.endRow > axis.bounds.endRow
      || footprint.startCol < axis.bounds.startCol || footprint.endCol > axis.bounds.endCol) {
      throw new Error('Sort range cannot cover only part of an array.')
    }
    const start = axis.horizontal ? footprint.startCol : footprint.startRow
    const end = axis.horizontal ? footprint.endCol : footprint.endRow
    const destination = destinations[start - axis.first]!
    for (let item = start + 1; item <= end; item++) {
      if (destinations[item - axis.first] !== destination + item - start) throw new Error('This sort order would split an array.')
    }
    arrayOwners.set(cellKey(cell.row, cell.col), axis.horizontal ? [cell.row, destination] : [destination, cell.col])
  }
  const nativeSource = workbook && sheet.nativeProtection?.flags.sheet === true ? cloneModel(workbook) : undefined
  const relocate = (row: number, column: number): readonly [number, number] => row >= axis.bounds.startRow && row <= axis.bounds.endRow
    && column >= axis.bounds.startCol && column <= axis.bounds.endCol
    ? axis.horizontal ? [row, destinations[column - axis.first]!] : [destinations[row - axis.first]!, column] : [row, column]
  // Sort sparse records, not the Cartesian product. Prepare every formula and
  // attachment destination before removing anything from the original range.
  const moved: Array<[string, SpreadsheetCell]> = [], remove: string[] = []
  for (const [key, source] of Object.entries(sheet.cells)) {
    const [row, col] = relocate(source.row, source.col)
    if (row === source.row && col === source.col) continue
    const id = cellKey(row, col), cell = { ...source, row, col, id }
    const formula = source.formula && translateFormula ? translateFormula(source.formula, row - source.row, col - source.col) : source.formula
    if (formula && source.formula !== formula) rewriteFormulaImportCell(cell, formula)
    const owner = readFormulaSpillOwner(source), target = owner?.sheetId === sheet.id && arrayOwners.get(cellKey(owner.row, owner.column))
    if (owner && target) cell.metadata = { ...cell.metadata, formulaSpillOwner: { ...owner, row: target[0], column: target[1] } }
    moved.push([id, cell]); remove.push(key)
  }
  const applyDrawings = axis.horizontal ? undefined : planSortedDrawings(sheet, axis.bounds, destinations, workbook)
  for (const key of remove) delete sheet.cells[key]
  for (const [key, cell] of moved) sheet.cells[key] = cell
  applyDrawings?.()
  if (sheet.cellNotes) sheet.cellNotes = sheet.cellNotes.map(note => rebaseSheetCellNote(note, ...relocate(note.row, note.col)))
  if (sheet.cellThreads) sheet.cellThreads = sheet.cellThreads.map(thread => {
    const [row, col] = relocate(thread.row, thread.col); return { ...thread, row, col }
  })
  if (sheet.autoFilter && rangesIntersect(sheet.autoFilter.range, range)) refreshAutoFilter(sheet, workbook)
  if (nativeSource && workbook) authorizeNativeAxisPlan(nativeSource, workbook)
  if (scope === 'worksheet') {
    delete sheet.legacySortHint
    sheet.sortInfo = { range: axis.bounds, orientation: axis.horizontal ? 'leftToRight' : 'topToBottom',
      criteria: criteria.map(({ column, direction, by }) => ({ column, direction, ...(by ? { by: normalizeSheetSortPredicate(by) } : {}) })), caseSensitive: options.caseSensitive === true }
  }
}

/** Stable offsets for either worksheet axis; Worker uses the identical index protocol. */
export function getSortedRowOrder(sheet: FilteredSpreadsheetSheet, range: CellRange, criteria: readonly SheetSortCriterion[], options: SortRangeOptions = {}, workbook?: WorkbookModel): number[] {
  validateRange(range)
  const axis = schedule(range, options)
  validateKeys(criteria, axis)
  const offsets = getSortableRowOffsets(sheet, range, options, workbook), visibleOrder = [...offsets]
  const collator = new Intl.Collator(options.locale ?? 'zh-CN', { numeric: true, sensitivity: options.caseSensitive ? 'variant' : 'base' })
  const read = (offset: number, key: number) => readCellValue(sheet.cells[cellKey(...axis.point(axis.first + offset, key))])
  const colorReader = criteria.some(key => key.by) ? createSheetSortColorReader(sheet, workbook) : undefined
  const reads = new Map<number, Map<number, ReturnType<NonNullable<typeof colorReader>>>>()
  const colors = (offset: number, key: number) => {
    let values = reads.get(key)
    if (!values) { values = new Map(); reads.set(key, values) }
    let value = values.get(offset)
    if (!value) { value = colorReader!(...axis.point(axis.first + offset, key)); values.set(offset, value) }
    return value
  }
  const levels = criteria.map(key => ({ ...key, by: normalizeSheetSortPredicate(key.by) }))
  visibleOrder.sort((left, right) => {
    for (const criterion of levels) {
      if (criterion.by) {
        const field = criterion.by.kind === 'cellColor' ? 'fill' : 'text', color = criterion.by.color
        const comparison = Number(colors(right, criterion.column)[field] === color) - Number(colors(left, criterion.column)[field] === color)
        if (comparison) return criterion.direction === 'ascending' ? comparison : -comparison
        continue
      }
      const l = read(left, criterion.column), r = read(right, criterion.column), comparison = compareValues(l, r, collator)
      if (comparison !== 0) {
        if (rank(l) === 4 || rank(r) === 4) return comparison
        return criterion.direction === 'ascending' ? comparison : -comparison
      }
    }
    return left - right
  })
  const order = Array.from({ length: axis.count }, (_, index) => index)
  offsets.forEach((destination, index) => { order[destination] = visibleOrder[index]! })
  return order
}

export function getNumericSortColumns(sheet: FilteredSpreadsheetSheet, range: CellRange, criteria: readonly SheetSortCriterion[], options: SortRangeOptions = {}, workbook?: WorkbookModel): NumericSortColumnData | null {
  const axis = schedule(range, options)
  validateKeys(criteria, axis)
  const destinationOffsets = getSortableRowOffsets(sheet, range, options, workbook)
  const readColors = criteria.some(key => key.by) ? createSheetSortColorReader(sheet, workbook) : undefined
  const columns = criteria.map(criterion => {
    const by = normalizeSheetSortPredicate(criterion.by)
    return destinationOffsets.map(offset => {
      const point = axis.point(axis.first + offset, criterion.column)
      if (by) return readColors!(...point)[by.kind === 'cellColor' ? 'fill' : 'text'] === by.color ? 0 : 1
      const value = readCellValue(sheet.cells[cellKey(...point)])
      return value === null || typeof value === 'number' ? value : Number.NaN
    })
  })
  if (columns.some(column => column.some(value => typeof value === 'number' && Number.isNaN(value)))) return null
  return { rowCount: destinationOffsets.length, columns, directions: criteria.map(criterion => criterion.direction), destinationOffsets }
}

/** The palette follows displayed sheet styles and the same header/orientation as the sort. */
export function sheetSortPalette(sheet: SpreadsheetSheet, range: CellRange, key: number, options: SortRangeOptions, workbook: WorkbookModel) {
  const axis = schedule(range, options), fill = new Set<string | null>(), text = new Set<string | null>()
  if (key >= axis.firstKey && key <= axis.lastKey) {
    const readColors = createSheetSortColorReader(sheet, workbook)
    for (const offset of getSortableRowOffsets(sheet, range, options, workbook)) {
      const color = readColors(...axis.point(axis.first + offset, key))
      fill.add(color.fill); text.add(color.text)
    }
  }
  return { fill, text }
}

/** Expands a Worker-sorted visible-row index list into a full range permutation.
 * Filtered and manually hidden rows retain their exact positions. */
export function expandVisibleSortOrder(rowCount: number, destinationOffsets: readonly number[], sortedIndices: readonly number[]): number[] {
  if (destinationOffsets.some((offset) => !Number.isSafeInteger(offset) || offset < 0 || offset >= rowCount)
    || new Set(destinationOffsets).size !== destinationOffsets.length) throw new RangeError('Visible row offsets must be a unique subset of the range')
  if (!isPermutation(sortedIndices, destinationOffsets.length)) throw new RangeError('Worker sort result is not a permutation of visible rows')
  const order = Array.from({ length: rowCount }, (_, index) => index)
  destinationOffsets.forEach((destinationOffset, index) => { order[destinationOffset] = destinationOffsets[sortedIndices[index]!]! })
  return order
}

export function getSortableRowOffsets(sheet: FilteredSpreadsheetSheet, range: CellRange, options: SortRangeOptions = {}, workbook?: WorkbookModel): number[] {
  const axis = schedule(range, options)
  const filter = !axis.horizontal && sheet.autoFilter ? { ...sheet.autoFilter } : undefined
  const filtered = new Set(filter ? refreshAutoFilter({ ...sheet, autoFilter: filter }, workbook) : [])
  const manuallyHidden = new Set(axis.horizontal ? sheet.hiddenColumns : sheet.hiddenRows)
  const hiddenSpans = axis.horizontal ? sheet.columnHiddenSpans : sheet.rowHiddenSpans
  const outlineHidden = sheet.outline ? getSheetOutlineHiddenSpans(sheet.outline, axis.horizontal ? 'column' : 'row',
    axis.horizontal ? getColumnCount(sheet) : getRowCount(sheet)) : []
  const dimension = axis.horizontal ? sheetColumnWidth : sheetRowHeight
  const result: number[] = []
  for (let position = axis.first; position <= axis.last; position++) {
    if (filtered.has(position) || manuallyHidden.has(position) || sheetAxisSpanAt(hiddenSpans, position)?.value
      || sheetAxisSpanAt(outlineHidden, position)?.value) continue
    if (dimension(sheet, position) > 0) result.push(position - axis.first)
  }
  return result
}

export function getFilteredRows(sheet: FilteredSpreadsheetSheet, workbook?: WorkbookModel): number[] {
  return sheet.autoFilter ? refreshAutoFilter(sheet, workbook) : []
}

export function cellKey(row: number, column: number): string { return `${row}:${column}` }

export function readCellValue(cell: SpreadsheetCell | undefined): CellScalar | { error: string } | null {
  if (!cell) return null
  if (cell.metadata?.error && typeof cell.metadata.error === 'string') return { error: cell.metadata.error }
  if (cell.dataType === 'e' || cell.dataType === 'error') return { error: typeof cell.value === 'string' ? cell.value : cell.display }
  if (cell.formula && cell.value == null && cell.display) {
    const cached = Number(cell.display)
    return Number.isFinite(cached) && cell.display.trim() !== '' ? cached : cell.display
  }
  return cell.value
}

function compileCondition(criteria: SheetConditionFilter): (value: ReturnType<typeof readCellValue>) => boolean {
  const { operator, value: expected, secondValue, caseSensitive } = criteria
  if (operator === 'isError') return isError
  if (operator === 'isBlank') return value => value === null || value === ''
  if (operator === 'isNotBlank') return value => value !== null && value !== ''
  if (expected === undefined) return () => false
  const text = String(expected)
  const equality = operator === 'equals' || operator === 'doesNotEqual'
  const mode = operator === 'contains' || operator === 'doesNotContain' ? 'substring'
    : operator === 'beginsWith' || operator === 'doesNotBeginWith' ? 'prefix'
      : operator === 'endsWith' || operator === 'doesNotEndWith' ? 'suffix'
        : equality && typeof expected === 'string' ? 'whole' : undefined
  const negate = operator === 'doesNotEqual' || operator === 'doesNotContain'
    || operator === 'doesNotBeginWith' || operator === 'doesNotEndWith'
  if (mode) {
    const matches = compileSheetFilterWildcard(text, caseSensitive, mode)
    return value => value !== null && !isError(value) && matches(String(value)) !== negate
  }
  const collator = new Intl.Collator('zh-CN', { sensitivity: caseSensitive ? 'variant' : 'base', numeric: true })
  return value => {
    if (value === null || isError(value)) return false
    if (equality && caseSensitive) return (String(value) === text) !== negate
    const compare = compareValues(value, expected, collator)
    switch (operator) {
      case 'equals': return compare === 0
      case 'doesNotEqual': return compare !== 0
      case 'greaterThan': return compare > 0
      case 'greaterThanOrEqual': return compare >= 0
      case 'lessThan': return compare < 0
      case 'lessThanOrEqual': return compare <= 0
      case 'between': return secondValue !== undefined && compare >= 0 && compareValues(value, secondValue, collator) <= 0
      case 'notBetween': return secondValue !== undefined && (compare < 0 || compareValues(value, secondValue, collator) > 0)
      default: return false
    }
  }
}

function normalizeCriteria(criteria: SheetFilterCriteria): SheetFilterCriteria {
  if (!criteria || (criteria.kind !== 'values' && criteria.kind !== 'condition' && criteria.kind !== 'color' && criteria.kind !== 'compound' && criteria.kind !== 'tableCondition')) throw new TypeError('Invalid filter criteria')
  if (criteria.kind === 'tableCondition') return { kind: 'tableCondition', filterInfo: normalizeSheetTableConditionInfo(criteria.filterInfo) }
  if (criteria.kind === 'compound') {
    if (criteria.join !== 'and' && criteria.join !== 'or' || !Array.isArray(criteria.conditions)
      || criteria.conditions.length < 1 || criteria.conditions.length > 2) throw new TypeError('Compound filters require one or two conditions and an AND/OR join')
    const first = normalizeCondition(criteria.conditions[0]!)
    return { kind: 'compound', join: criteria.join, conditions: criteria.conditions.length === 1 ? [first] : [first, normalizeCondition(criteria.conditions[1]!)] }
  }
  if (criteria.kind === 'color') {
    if (criteria.cellFillColors === undefined && criteria.cellTextColors === undefined) throw new TypeError('Color filter needs fill or text colors')
    for (const key of ['cellFillColors', 'cellTextColors'] as const) {
      const values = criteria[key]
      if (values !== undefined && (!Array.isArray(values) || values.length > 4096 || values.some(color => key === 'cellFillColors' && color === null ? false
        : typeof color !== 'string' || !color.trim() || color.length > 256))) throw new TypeError('Invalid filter colors')
    }
    return { kind: 'color', ...(criteria.cellFillColors === undefined ? {} : { cellFillColors: [...criteria.cellFillColors] }),
      ...(criteria.cellTextColors === undefined ? {} : { cellTextColors: [...criteria.cellTextColors] }) }
  }
  if (criteria.kind === 'values') {
    if (!Array.isArray(criteria.selectedItems)) throw new TypeError('Value filter needs a selectedItems array')
    for (const value of criteria.selectedItems) if (value !== null && typeof value !== 'string' && typeof value !== 'boolean'
      && !(typeof value === 'number' && Number.isFinite(value))) throw new TypeError('Value filter items must be null or finite scalar values')
    if (criteria.selectionMode !== undefined && criteria.selectionMode !== 'include' && criteria.selectionMode !== 'exclude') throw new TypeError('Invalid value filter selection mode')
    if (criteria.comparison !== undefined && criteria.comparison !== 'tableText') throw new TypeError('Invalid value filter comparison mode')
    if (criteria.comparison === 'tableText' && (criteria.recordSelection !== undefined || Array.from(criteria.selectedItems).some(item => typeof item !== 'string'))) throw new TypeError('Table text filters require string keys and cannot also contain typed record selection')
    if (criteria.recordDate1904 !== undefined && typeof criteria.recordDate1904 !== 'boolean') throw new TypeError('Invalid record calendar context')
    return { kind: 'values', selectedItems: [...criteria.selectedItems], ...(criteria.selectionMode === 'exclude' ? { selectionMode: 'exclude' as const } : {}),
      ...(criteria.comparison === 'tableText' ? { comparison: 'tableText' as const } : {}),
      ...(criteria.recordSelection ? { recordSelection: normalizePivotRecordSelection(criteria.recordSelection) } : {}),
      ...(criteria.recordDate1904 !== undefined ? { recordDate1904: criteria.recordDate1904 } : {}) }
  }
  return normalizeCondition(criteria)
}
function normalizeCondition(criteria: SheetConditionFilter): SheetConditionFilter {
  if (!criteria || criteria.kind !== 'condition') throw new TypeError('Compound filter conditions cannot be nested or contain value/color criteria')
  const operators: SheetFilterConditionOperator[] = ['equals', 'doesNotEqual', 'greaterThan', 'greaterThanOrEqual', 'lessThan', 'lessThanOrEqual', 'between', 'notBetween', 'contains', 'doesNotContain', 'beginsWith', 'doesNotBeginWith', 'endsWith', 'doesNotEndWith', 'isBlank', 'isNotBlank', 'isError']
  if (!operators.includes(criteria.operator)) throw new TypeError(`Unsupported filter operator: ${criteria.operator}`)
  if (!['isBlank', 'isNotBlank', 'isError'].includes(criteria.operator) && criteria.value === undefined) throw new TypeError('Filter condition requires a comparison value')
  if ((criteria.operator === 'between' || criteria.operator === 'notBetween') && criteria.secondValue === undefined) throw new TypeError('Between filters require two comparison values')
  if (criteria.caseSensitive !== undefined && typeof criteria.caseSensitive !== 'boolean') throw new TypeError('Filter case sensitivity must be boolean')
  for (const value of [criteria.value, criteria.secondValue]) if (value !== undefined && value !== null && typeof value !== 'string'
    && typeof value !== 'boolean' && !(typeof value === 'number' && Number.isFinite(value))) throw new TypeError('Filter comparison values must be finite scalar values')
  return { ...criteria }
}

function cloneCriteria(value: Record<number, SheetFilterCriteria>): Record<number, SheetFilterCriteria> {
  return Object.fromEntries(Object.entries(value).map(([column, criteria]) => [column, normalizeCriteria(criteria)]))
}
function sameFilterValue(left: CellScalar | { error: string } | null, right: CellScalar): boolean {
  if (isError(left)) return false
  if (left === null || right === null) return left === right
  return typeof left === typeof right && Object.is(left, right)
}
function compareValues(left: CellScalar | { error: string } | null, right: CellScalar | { error: string } | null, collator: Intl.Collator): number {
  const leftRank = rank(left), rightRank = rank(right)
  const leftBlank = leftRank === 4, rightBlank = rightRank === 4
  if (leftBlank || rightBlank) return leftBlank === rightBlank ? 0 : leftBlank ? 1 : -1
  if (leftRank !== rightRank) return leftRank - rightRank
  if (left === null || right === null || isError(left) || isError(right)) return 0
  if (typeof left === 'number' && typeof right === 'number') return left < right ? -1 : left > right ? 1 : 0
  if (typeof left === 'boolean' && typeof right === 'boolean') return Number(left) - Number(right)
  return collator.compare(String(left), String(right))
}
function rank(value: CellScalar | { error: string } | null): number {
  if (typeof value === 'number') return 0
  if (typeof value === 'string' && value !== '') return 1
  if (typeof value === 'boolean') return 2
  if (isError(value)) return 3
  return 4
}
function isError(value: unknown): value is { error: string } { return Boolean(value && typeof value === 'object' && 'error' in value) }
function validateRange(range: CellRange): void {
  if (!range || ![range.startRow, range.startCol, range.endRow, range.endCol].every((value) => Number.isSafeInteger(value) && value >= 0) || range.endRow < range.startRow || range.endCol < range.startCol) throw new RangeError('Invalid worksheet range')
}
function getRowCount(sheet: SpreadsheetSheet): number { let count = Math.max(sheet.rowCount ?? 0, 1); for (const cell of Object.values(sheet.cells)) count = Math.max(count, cell.row + 1); return count }
function getColumnCount(sheet: SpreadsheetSheet): number { let count = Math.max(sheet.columnCount ?? 0, 1); for (const cell of Object.values(sheet.cells)) count = Math.max(count, cell.col + 1); return count }
function sameRange(left: CellRange, right: CellRange): boolean { return left.startRow === right.startRow && left.startCol === right.startCol && left.endRow === right.endRow && left.endCol === right.endCol }
function rangesIntersect(left: CellRange, right: CellRange): boolean { return left.startRow <= right.endRow && left.endRow >= right.startRow && left.startCol <= right.endCol && left.endCol >= right.startCol }
function isPermutation(order: readonly number[], rowCount: number): boolean {
  if (order.length !== rowCount) return false
  const seen = new Uint8Array(rowCount)
  for (const index of order) { if (!Number.isSafeInteger(index) || index < 0 || index >= rowCount || seen[index]) return false; seen[index] = 1 }
  return true
}
