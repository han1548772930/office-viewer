import { SheetCopyTypes } from '../../domain/sheet-clipboard-modes.ts'
import type { CellRange, SpreadsheetCell, SpreadsheetSheet, WorkbookModel } from '../../domain/model.ts'
import { DEFAULT_SHEET_COLUMN_COUNT, DEFAULT_SHEET_ROW_COUNT } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { validateSheetDataValidationChanges, type SheetValidationIssue } from '../sheet-validation/validation-engine.ts'
import { sheetValidationSourceReader } from '../sheet-validation/validation-value-read.ts'
import { copyWorkbookFormulaClock } from '../formula/workbook-formula-clock.ts'
import { canViewProtectedRanges, canViewWorksheetProtection } from '../sheet-protection/range-protection.ts'
import { createSheetClipboardPastedCell } from './sheet-clipboard-cell.ts'
import { sheetClipboardCellAt } from './sheet-clipboard-data.ts'
import { pasteSheetClipboardRangeResources } from './sheet-clipboard-resources.ts'
import { sheetClipboardRowsToRanges, type SheetClipboardTargetGeometry } from './sheet-clipboard-target.ts'
import type { SheetClipboardSnapshot } from './sheet-clipboard-types.ts'
import { clearSpreadsheetCellContent } from './sheet-clear-command.ts'
import { createSheetFillSeriesPattern, sheetFillSeriesValueAt, type SheetFillSeriesPattern } from './sheet-fill-series.ts'
import { resolveSheetFillTarget, type SheetFillTarget } from './sheet-fill-target.ts'
import type { SheetFillApplyType } from './sheet-fill.ts'
import { classifySheetNumberFormat, formatSheetValue } from './sheet-number-format.ts'
import { assertSheetRangesEditable, sheetRangeContainsCell, sheetRangesEqual, sheetRangesIntersect } from './sheet-range-command.ts'
import { hasInheritedSheetStyle, resolveSheetCellStyle } from './sheet-style-inheritance.ts'
import { captureSheetStyleRegion, explicitSheetCellStyle } from './sheet-style-region.ts'
import { equivalentModelData } from '../../platform/commands/model-equivalence.ts'
import { assertFormulaSpillContentEdit } from './sheet-formula-spill-protection.ts'
import { sheetClipboardSpillProjection } from './sheet-formula-clipboard.ts'
import { fixedFormulaRange, readFixedFormulaSize } from '../formula/formula-fixed-array.ts'
import { readFormulaSpillOwner } from '../formula/formula-spill.ts'
import { readFormulaPresentation } from '../formula/formula-presentation.ts'
import { assertSheetRangeWork, drainSheetRangePlan, sheetRangePositions } from './sheet-range-execution.ts'

export const SHEET_AUTO_FILL_COMMAND = 'sheet.command.auto-fill'
export const SHEET_REFILL_COMMAND = 'sheet.command.refill'
export const SHEET_COPY_DOWN_COMMAND = 'sheet.command.copy-down'
export const SHEET_COPY_RIGHT_COMMAND = 'sheet.command.copy-right'
export const SHEET_AUTO_CLEAR_COMMAND = 'sheet.command.auto-clear-content'
export const SHEET_FILL_COMMAND_IDS = [SHEET_AUTO_FILL_COMMAND, SHEET_REFILL_COMMAND, SHEET_COPY_DOWN_COMMAND,
  SHEET_COPY_RIGHT_COMMAND, SHEET_AUTO_CLEAR_COMMAND] as const
export const SHEET_FILL_SYNC_CELL_BUDGET = 100_000

export interface SheetAutoFillResult {
  accepted: boolean
  changed: boolean
  selection?: CellRange
  ranges: CellRange[]
  applyType: SheetFillApplyType
  supportsSeries: boolean
  issues: SheetValidationIssue[]
  sessionId?: string
  reason?: 'empty-source' | 'same-range' | 'validation' | 'stale-target' | 'stale-fill'
}
export interface SheetAutoFillPlan {
  sheet?: SpreadsheetSheet
  result: SheetAutoFillResult
  target?: SheetFillTarget
}
const mod = (value: number, length: number): number => (value % length + length) % length

function filteredRows(workbook: WorkbookModel, sheet: SpreadsheetSheet): Set<number> {
  return new Set([...(sheet.autoFilter?.filteredRows ?? []), ...(workbook.tables ?? []).filter(table => table.sheetId === sheet.id)
    .flatMap(table => table.autoFilter?.filteredRows ?? [])])
}
function rowsFor(range: CellRange, filtered: ReadonlySet<number>): number[] {
  const rows: number[] = []
  for (let row = range.startRow; row <= range.endRow; row++) if (!filtered.has(row)) rows.push(row)
  return rows
}
function assertCompleteMerges(sheet: SpreadsheetSheet, range: CellRange): void {
  for (const merge of sheet.mergedRanges) if (sheetRangesIntersect(merge, range)
    && (!sheetRangeContainsCell(range, merge.startRow, merge.startCol) || !sheetRangeContainsCell(range, merge.endRow, merge.endCol))) {
    throw new RangeError('填充范围不能截断合并单元格。')
  }
}
function cellIndex(sheet: SpreadsheetSheet): Map<string, SpreadsheetCell> {
  return new Map(Object.values(sheet.cells).map(cell => [`${cell.row}:${cell.col}`, cell]))
}
function seedPattern(cells: readonly (SpreadsheetCell | undefined)[]): SheetFillSeriesPattern {
  return createSheetFillSeriesPattern(cells.map(cell => ({ value: cell?.value ?? null, formula: cell?.formula,
    image: Boolean(cell?.image || readFormulaPresentation(cell)?.kind === 'image'),
    date: cell !== undefined && ['date', 'time', 'datetime', 'duration'].includes(classifySheetNumberFormat(cell.style.numberFormat)) })))
}
function setSeriesValue(cell: SpreadsheetCell, value: string | number | boolean | null, workbook: WorkbookModel, region?: string): void {
  cell.value = value; cell.formula = null; cell.cachedDataType = null
  cell.dataType = value === null ? 'blank' : typeof value === 'number' ? 'number' : typeof value === 'boolean' ? 'boolean' : 'text'
  cell.display = formatSheetValue(value, cell.style.numberFormat, workbook.date1904, region) ?? String(value ?? '')
  delete cell.richText; delete cell.image
  if (cell.metadata) {
    delete cell.metadata.formulaError; delete cell.metadata.formulaSpill; delete cell.metadata.formulaSpillBlocked
    delete cell.metadata.formulaSpillOwner; delete cell.metadata.formulaPresentation
    delete cell.metadata.publicBody; delete cell.metadata.sheetImagePublicDrawingId
  }
}

function sourceSnapshot(workbook: WorkbookModel, sheet: SpreadsheetSheet, source: CellRange, rows: number[], columns: number[]): SheetClipboardSnapshot {
  const merges = sheet.mergedRanges.filter(merge => sheetRangesIntersect(merge, source)).map(merge => {
    const startRow = rows.indexOf(merge.startRow), endRow = rows.indexOf(merge.endRow)
    if (startRow < 0 || endRow < 0 || endRow - startRow !== merge.endRow - merge.startRow) {
      throw new RangeError('源合并单元格不能跨过筛选隐藏行。')
    }
    return { startRow, endRow, startCol: merge.startCol - source.startCol, endCol: merge.endCol - source.startCol }
  })
  const rowOffsets = new Map(rows.map((row, offset) => [row, offset])), cells: Record<string, SpreadsheetCell> = {}
  for (const cell of Object.values(sheet.cells)) {
    const row = rowOffsets.get(cell.row), col = cell.col - source.startCol
    if (row === undefined || col < 0 || col >= columns.length) continue
    cells[`${row}:${col}`] = { ...cloneModel(cell), id: `${row}:${col}`, row, col,
      style: resolveSheetCellStyle(sheet, cell.row, cell.col, cell, workbook) }
  }
  return { version: 1, id: 'auto-fill-source', copyType: SheetCopyTypes.Copy, formulaOnly: false, rows, columns, cells, merges,
    styleRegion: captureSheetStyleRegion(sheet, rows, columns, workbook),
    columnWidths: [], conditionalFormats: sheet.conditionalFormats ? cloneModel(sheet.conditionalFormats) : undefined,
    dataValidations: sheet.dataValidations ? cloneModel(sheet.dataValidations) : undefined }
}

interface FillTile { source: number[]; target: number[]; offset: number }
function tiles(source: readonly number[], target: readonly number[], backwards: boolean): FillTile[] {
  const result: FillTile[] = []
  let offset = backwards ? mod(-target.length, source.length) : 0
  for (let index = 0; index < target.length;) {
    const count = Math.min(source.length - offset, target.length - index)
    result.push({ source: source.slice(offset, offset + count), target: target.slice(index, index + count), offset })
    index += count; offset = 0
  }
  return result
}

/** Each partial/backward tile has an exact source projection; clipboard resource hooks remain the shared implementation. */
function applyRangeResources(sheet: SpreadsheetSheet, snapshot: SheetClipboardSnapshot, targetRows: number[], targetColumns: number[],
  target: SheetFillTarget, applyType: SheetFillApplyType): void {
  const vertical = target.direction === 'up' || target.direction === 'down'
  const rowTiles = vertical ? tiles(snapshot.rows, targetRows, target.direction === 'up') : [{ source: snapshot.rows, target: targetRows, offset: 0 }]
  const columnTiles = vertical ? [{ source: snapshot.columns, target: targetColumns, offset: 0 }]
    : tiles(snapshot.columns, targetColumns, target.direction === 'left')
  const conditional = applyType === 'NO_FORMAT' && sheet.conditionalFormats ? cloneModel(sheet.conditionalFormats) : undefined
  for (const rowTile of rowTiles) for (const columnTile of columnTiles) {
    const local = { ...snapshot, rows: rowTile.source, columns: columnTile.source }
    const geometry: SheetClipboardTargetGeometry = { rows: rowTile.target, columns: columnTile.target,
      ranges: sheetClipboardRowsToRanges(rowTile.target, columnTile.target[0]!, columnTile.target.at(-1)!), merges: [] }
    pasteSheetClipboardRangeResources(sheet, local, geometry, applyType === 'ONLY_FORMAT' ? 'formats' : 'all')
    if (applyType === 'NO_FORMAT') continue
    for (const merge of snapshot.merges) {
      const top = snapshot.rows[merge.startRow]!, bottom = snapshot.rows[merge.endRow]!
      const left = snapshot.columns[merge.startCol]!, right = snapshot.columns[merge.endCol]!
      const sourceRange = { startRow: rowTile.source[0]!, endRow: rowTile.source.at(-1)!, startCol: columnTile.source[0]!, endCol: columnTile.source.at(-1)! }
      if (!sheetRangesIntersect(mergeRange(snapshot, merge), sourceRange)) continue
      const startRow = rowTile.source.indexOf(top), endRow = rowTile.source.indexOf(bottom)
      const startCol = columnTile.source.indexOf(left), endCol = columnTile.source.indexOf(right)
      if ([startRow, endRow, startCol, endCol].some(index => index < 0)) throw new RangeError('填充目标不能截断源合并单元格。')
      const projected = { startRow: rowTile.target[startRow]!, endRow: rowTile.target[endRow]!,
        startCol: columnTile.target[startCol]!, endCol: columnTile.target[endCol]! }
      if (projected.endRow - projected.startRow !== bottom - top) throw new RangeError('目标合并单元格不能跨过筛选隐藏行。')
      if (!sheet.mergedRanges.some(value => sheetRangesEqual(value, projected))) sheet.mergedRanges.push(projected)
    }
  }
  if (applyType === 'NO_FORMAT') sheet.conditionalFormats = conditional
}
function mergeRange(snapshot: SheetClipboardSnapshot, merge: CellRange): CellRange {
  return { startRow: snapshot.rows[merge.startRow]!, endRow: snapshot.rows[merge.endRow]!,
    startCol: snapshot.columns[merge.startCol]!, endCol: snapshot.columns[merge.endCol]! }
}

/** A detached candidate includes content, styles, validation, CF and merges before any publication. */
export function createSheetAutoFillPlan(workbook: WorkbookModel, sheetId: string, source: CellRange, selection: CellRange,
  options: { applyType?: SheetFillApplyType; userId?: string; region?: string; allowClear?: boolean } = {}): SheetAutoFillPlan {
  return drainSheetRangePlan(iterateSheetAutoFillPlan(workbook, sheetId, source, selection, options))
}
export function* iterateSheetAutoFillPlan(workbook: WorkbookModel, sheetId: string, source: CellRange, selection: CellRange,
  options: { applyType?: SheetFillApplyType; userId?: string; region?: string; allowClear?: boolean } = {}): Generator<number, SheetAutoFillPlan> {
  const applyType = options.applyType ?? 'COPY', result: SheetAutoFillResult = { accepted: false, changed: false,
    ranges: [], issues: [], applyType, supportsSeries: false }
  const target = resolveSheetFillTarget(source, selection, options.allowClear ?? true)
  if (!target) return { result: { ...result, reason: 'same-range' } }
  const original = workbook.sheets.find(sheet => sheet.id === sheetId)
  if (!original) return { result: { ...result, reason: 'stale-target' } }
  const work = (source.endRow - source.startRow + 1) * (source.endCol - source.startCol + 1)
    + (target.destination.endRow - target.destination.startRow + 1) * (target.destination.endCol - target.destination.startCol + 1)
  assertSheetRangeWork(work, SHEET_FILL_SYNC_CELL_BUDGET, '填充范围超出当前同步预算，请使用异步填充。')
  const userId = options.userId ?? 'local-user'
  if (!canViewWorksheetProtection(original, userId) || !canViewProtectedRanges(original, [source], userId)) throw new Error('没有读取填充源区域的权限。')
  assertCompleteMerges(original, source); assertCompleteMerges(original, target.destination)
  const filtered = filteredRows(workbook, original), sourceRows = rowsFor(source, filtered), destinationRows = rowsFor(target.destination, filtered)
  const destinationColumns = Array.from({ length: target.destination.endCol - target.destination.startCol + 1 }, (_, index) => target.destination.startCol + index)
  const ranges = sheetClipboardRowsToRanges(destinationRows, target.destination.startCol, target.destination.endCol)
  if (!sourceRows.length || !destinationRows.length) return { result: { ...result, reason: 'empty-source' }, target }
  for (const merge of original.mergedRanges) if (ranges.some(range => sheetRangesIntersect(range, merge))
    && !ranges.some(range => sheetRangeContainsCell(range, merge.startRow, merge.startCol) && sheetRangeContainsCell(range, merge.endRow, merge.endCol))) {
    throw new RangeError('目标合并单元格不能跨过筛选隐藏行。')
  }
  assertSheetRangesEditable(original, ranges, userId)
  if (target.clear || applyType !== 'ONLY_FORMAT') assertFormulaSpillContentEdit(original, ranges)
  const sheet = cloneModel(original), index = cellIndex(original)
  let processed = 0
  yield processed
  if (target.clear) {
    for (const [key, cell] of Object.entries(sheet.cells)) {
      if (ranges.some(range => sheetRangeContainsCell(range, cell.row, cell.col))) sheet.cells[key] = clearSpreadsheetCellContent(cell)
      if (++processed % 1024 === 0) yield processed
    }
    return { sheet, target, result: { ...result, accepted: true, changed: !equivalentModelData(sheet, original), selection: target.selection, ranges } }
  }
  sheet.rowCount = Math.max(sheet.rowCount ?? DEFAULT_SHEET_ROW_COUNT, target.selection.endRow + 1)
  sheet.columnCount = Math.max(sheet.columnCount ?? DEFAULT_SHEET_COLUMN_COUNT, target.selection.endCol + 1)
  const sourceColumns = Array.from({ length: source.endCol - source.startCol + 1 }, (_, col) => source.startCol + col)
  const vertical = target.direction === 'up' || target.direction === 'down'
  const snapshot = sourceSnapshot(workbook, original, source, sourceRows, sourceColumns)
  const patterns = vertical ? sourceColumns.map((_, col) => seedPattern(sourceRows.map((_, row) => sheetClipboardCellAt(snapshot, row, col))))
    : sourceRows.map((_, row) => seedPattern(sourceColumns.map((_, col) => sheetClipboardCellAt(snapshot, row, col))))
  const effectiveType = options.applyType ?? (patterns.every(pattern => pattern.preferredApplyType === 'COPY') ? 'COPY' : 'SERIES')
  if (effectiveType !== 'ONLY_FORMAT') for (const cell of Object.values(original.cells)) {
    const fixed = fixedFormulaRange(cell, cell.row, cell.col)
    if (!fixed || !sheetRangesIntersect(fixed, source)) continue
    const first = sourceRows.indexOf(fixed.startRow), last = sourceRows.indexOf(fixed.endRow)
    if (first < 0 || last - first !== fixed.endRow - fixed.startRow || fixed.startCol < source.startCol || fixed.endCol > source.endCol) {
      throw new RangeError('填充源不能只包含固定数组的一部分。')
    }
  }
  if (effectiveType !== 'NO_FORMAT') sheet.mergedRanges = sheet.mergedRanges.filter(merge => !ranges.some(range => sheetRangesIntersect(range, merge)))
  const changedPositions: Array<{ row: number; column: number }> = []
  for (const address of sheetRangePositions(destinationRows, destinationColumns,
    { sourceRows: sourceRows.length, sourceColumns: sourceColumns.length, direction: target.direction })) {
    const { row, col, ordinal, sourceRowOffset, sourceColOffset, rowOffset: r, colOffset: c } = address
    const sourceRow = sourceRows[sourceRowOffset]!, sourceCol = sourceColumns[sourceColOffset]!
    const seed = sheetClipboardCellAt(snapshot, sourceRowOffset, sourceColOffset), existing = index.get(`${row}:${col}`)
    const fixed = effectiveType !== 'ONLY_FORMAT' && readFixedFormulaSize(seed)
    if (fixed) {
      const endRow = destinationRows[r + fixed.rows - 1], endCol = destinationColumns[c + fixed.columns - 1]
      if (endRow !== row + fixed.rows - 1 || endCol !== col + fixed.columns - 1
        || original.mergedRanges.some(merge => sheetRangesIntersect(merge, { startRow: row, endRow, startCol: col, endCol }))) {
        throw new RangeError('目标边界、筛选行或合并单元格会拆开固定数组。')
      }
    }
    const sourceIsVirtual = !snapshot.cells[`${sourceRowOffset}:${sourceColOffset}`]
    const targetStyle = resolveSheetCellStyle(original, row, col, existing, workbook)
    const spill = sheetClipboardSpillProjection(snapshot, destinationRows, destinationColumns, r, c, sheet.id,
      original.id, sourceRowOffset, sourceColOffset)
    const owner = effectiveType !== 'ONLY_FORMAT' && readFormulaSpillOwner(seed)
    if (owner && owner.sheetId === original.id && readFixedFormulaSize(original.cells[`${owner.row}:${owner.column}`]) && !spill.copiedSpillOwner) {
      throw new RangeError('目标边界不能只接收固定数组的一部分。')
    }
    let cell = createSheetClipboardPastedCell(seed, existing, { row, col }, effectiveType === 'ONLY_FORMAT' ? 'formats' : 'all', {
      date1904: workbook.date1904, region: options.region, rowDelta: row - sourceRow, columnDelta: col - sourceCol,
      sourceIsVirtual: effectiveType !== 'NO_FORMAT' && sourceIsVirtual, targetStyle,
      targetHasInheritedStyle: hasInheritedSheetStyle(original, row, col, workbook, existing?.themeStyle), ...spill })
    const key = `${row}:${col}`
    if (cell && effectiveType !== 'ONLY_FORMAT' && effectiveType !== 'COPY' && !seed?.formula && !seed?.image
      && !spill.sourceSpillAnchorIncluded && readFormulaPresentation(seed)?.kind !== 'image') {
      const generated = sheetFillSeriesValueAt(patterns[vertical ? c : r]!, ordinal)
      if (generated !== undefined && patterns[vertical ? c : r]!.supportsSeries) setSeriesValue(cell, generated, workbook, options.region)
    }
    if (effectiveType === 'NO_FORMAT') {
      if (cell && sourceIsVirtual && !existing && cell.value === null && !cell.formula && !cell.richText?.length && !cell.sparkline && !cell.image) cell = undefined
      if (cell) {
        cell.style = cloneModel(targetStyle)
        cell.authoredStyle = existing?.authoredStyle === undefined ? existing ? undefined : {} : cloneModel(existing.authoredStyle)
        cell.authoredStyleReference = existing?.authoredStyleReference
        cell.clearedStyleProperties = existing?.clearedStyleProperties ? [...existing.clearedStyleProperties] : undefined
        cell.themeStyle = existing?.themeStyle === undefined ? undefined : cloneModel(existing.themeStyle)
        if (!cell.formula) cell.display = formatSheetValue(cell.value, cell.style.numberFormat, workbook.date1904, options.region) ?? String(cell.value ?? '') }
      else if (existing) cell = { ...clearSpreadsheetCellContent(existing), id: key, row, col }
    }
    // Equal direct formatting does not acquire a complete set of default overrides
    // simply because the fill planner sampled its effective presentation.
    if (cell && seed && effectiveType !== 'NO_FORMAT'
      && !hasInheritedSheetStyle(original, sourceRow, sourceCol, workbook, seed.themeStyle)
      && !hasInheritedSheetStyle(original, row, col, workbook, existing?.themeStyle)
      && seed.authoredStyleReference === existing?.authoredStyleReference
      && equivalentModelData(seed.clearedStyleProperties, existing?.clearedStyleProperties)
      && equivalentModelData(seed.authoredStyle ?? seed.style, existing?.authoredStyle ?? (existing ? existing.style : {}))
      && equivalentModelData(explicitSheetCellStyle(cell.style), explicitSheetCellStyle(targetStyle))) {
      cell.style = cloneModel(existing?.style ?? targetStyle)
      if (existing && existing.authoredStyle === undefined) delete cell.authoredStyle
      else cell.authoredStyle = cloneModel(existing?.authoredStyle ?? {})
      if (existing?.authoredStyleReference === undefined) delete cell.authoredStyleReference
      else cell.authoredStyleReference = existing.authoredStyleReference
      if (existing?.clearedStyleProperties === undefined) delete cell.clearedStyleProperties
      else cell.clearedStyleProperties = [...existing.clearedStyleProperties]
    }
    if (existing && existing.id !== key) delete sheet.cells[existing.id]
    if (cell) sheet.cells[key] = cell
    else delete sheet.cells[key]
    changedPositions.push({ row, column: col })
    if (++processed % 1024 === 0) yield processed
  }
  yield processed
  applyRangeResources(sheet, snapshot, destinationRows, destinationColumns, target, effectiveType)
  yield processed
  if (effectiveType !== 'ONLY_FORMAT') {
    const validationPositions = changedPositions.filter(({ row, column }) => {
      const merge = sheet.mergedRanges.find(item => sheetRangeContainsCell(item, row, column))
      if (!merge || merge.startRow === row && merge.startCol === column) return true
      const cell = sheet.cells[`${row}:${column}`]
      if (cell) sheet.cells[`${row}:${column}`] = clearSpreadsheetCellContent(cell)
      return false
    })
    const candidate = copyWorkbookFormulaClock(workbook, { ...workbook, sheets: workbook.sheets.map(item => item.id === sheetId ? sheet : item) })
    const validation = validateSheetDataValidationChanges(candidate, sheetId, validationPositions, sheetValidationSourceReader(userId), options.region)
    result.issues = validation.issues
    if (validation.blocked) return { target, result: { ...result, applyType: effectiveType, issues: validation.issues,
      supportsSeries: patterns.some(pattern => pattern.supportsSeries), reason: 'validation' } }
  }
  return { sheet, target, result: { ...result, applyType: effectiveType, accepted: true, selection: target.selection, ranges,
    supportsSeries: patterns.some(pattern => pattern.supportsSeries), changed: !equivalentModelData(sheet, original) } }
}
