import type { CellRange, SheetTableModel, SpreadsheetCell, WorkbookModel } from '../../domain/model.ts'
import { normalizeSheetCommandRange, sheetRangeContainsCell, sheetRangesEqual } from '../sheet-workbench/sheet-range-command.ts'
import { compactSheetClipboardRanges } from '../sheet-workbench/sheet-clipboard-changes.ts'
import { createSheetSelectionAxisIndexes } from '../sheet-workbench/sheet-selection.ts'
import { translateFormulaReferenceAreas } from '../formula/formula-reference-areas.ts'
import { fillSheetTableCalculatedColumns } from './sheet-table-calculated-columns.ts'
import { prepareSheetTableConfigMetadata } from './sheet-table-config.ts'
import { requireSheetTable, sheetTableDataRows } from './sheet-table-filter.ts'

export interface SheetTableWriteExpansionInput {
  sheetId: string
  /** Callers signal an actual editor/paste write; never infer it from a diff. */
  source: 'input' | 'paste'
  ranges: readonly CellRange[]
  /** Includes explicit empty paste values. Frozen before any generated fill. */
  writtenCells?: readonly { row: number; column: number }[]
}
export interface SheetTableWriteExpansionResult {
  tableIds: string[]
  addedRanges: CellRange[]
  calculatedRanges: CellRange[]
}
export interface SheetTableTabSelection {
  ranges: readonly (CellRange | { startRow: number; endRow: number; startColumn: number; endColumn: number })[]
  primary?: { row: number; column: number } | null
}
export interface SheetTableTabNavigationPlan {
  tableId: string
  nextCell: { row: number; column: number }
  /** The caller composes the existing physical row planner with its input. */
  append?: { index: number; count: 1 }
}

function hasContent(cell: SpreadsheetCell | undefined): boolean {
  return !!cell && (!!cell.formula || cell.value !== null && cell.value !== undefined && cell.value !== ''
    || !!cell.image || !!cell.hyperlink || !!cell.sparkline || !!cell.richText?.some(run => typeof run.text === 'string' && run.text.length > 0))
}
const pointRange = (row: number, column: number): CellRange => ({ startRow: row, endRow: row, startCol: column, endCol: column })
function shape(table: SheetTableModel): string { return JSON.stringify([table.range, table.columns.map(column => column.id)]) }

/** Mutates only the detached write candidate. No command/history is executed.
 * Metadata growth does not shift worksheet cells. The transaction owner must
 * validate its complete candidate, permissions and generated formula writes. */
export function applySheetTableWriteExpansion(candidate: WorkbookModel, original: WorkbookModel, input: SheetTableWriteExpansionInput): SheetTableWriteExpansionResult {
  if (candidate === original || candidate.id !== original.id || !input || typeof input.sheetId !== 'string'
    || !input.sheetId || input.source !== 'input' && input.source !== 'paste' || !Array.isArray(input.ranges)) throw new TypeError('表格扩展必须属于同一工作簿的独立写入候选。')
  const beforeSheet = original.sheets.find(sheet => sheet.id === input.sheetId), initialSheet = candidate.sheets.find(sheet => sheet.id === input.sheetId)
  if (!beforeSheet || !initialSheet) throw new RangeError('表格扩展的工作表已移除。')
  const ranges = input.ranges.map(normalizeSheetCommandRange)
  if (input.source === 'input' && (ranges.length !== 1 || ranges[0]!.startRow !== ranges[0]!.endRow || ranges[0]!.startCol !== ranges[0]!.endCol)) throw new TypeError('普通输入扩表需要一个真实单格。')
  if (input.writtenCells !== undefined && !Array.isArray(input.writtenCells)) throw new TypeError('表格扩展的写入位置无效。')
  const written = input.writtenCells === undefined ? undefined : new Set(input.writtenCells.map(cell => {
    if (!cell || !Number.isSafeInteger(cell.row) || !Number.isSafeInteger(cell.column) || !ranges.some(range => sheetRangeContainsCell(range, cell.row, cell.column))) throw new RangeError('表格扩展的写入位置不属于原写入范围。')
    return `${cell.row}:${cell.column}`
  }))
  const wasWritten = (row: number, column: number): boolean => written ? written.has(`${row}:${column}`) : ranges.some(range => sheetRangeContainsCell(range, row, column))
  // Capture the real write footprint before any table header or formula fill.
  const probes = written ? [...written].map(key => initialSheet.cells[key]) : input.source === 'input'
    ? [initialSheet.cells[`${ranges[0]!.startRow}:${ranges[0]!.startCol}`]] : Object.values(initialSheet.cells)
  const nonemptyWrites = probes.filter((cell): cell is SpreadsheetCell => !!cell && wasWritten(cell.row, cell.col) && hasContent(cell))
  const result: SheetTableWriteExpansionResult = { tableIds: [], addedRanges: [], calculatedRanges: [] }
  const plans = (original.tables ?? []).filter(table => table.sheetId === input.sheetId).flatMap(table => {
    const current = candidate.tables?.find(current => current.id === table.id && current.sheetId === table.sheetId)
    // A cut, structural paste or another owner already changed its identity.
    if (!current || shape(current) !== shape(table)) return []
    let endRow = table.range.endRow, endCol = table.range.endCol
    for (const range of ranges) {
      if (!nonemptyWrites.some(cell => sheetRangeContainsCell(range, cell.row, cell.col))) continue
      if ((candidate.tables ?? []).some(peer => peer.id !== table.id && peer.sheetId === table.sheetId
        && sheetRangeContainsCell(peer.range, range.startRow, range.startCol))) continue
      const below = !table.showTotalsRow && range.startRow === table.range.endRow + 1
        && range.startCol >= table.range.startCol && range.endCol <= table.range.endCol
        && (input.source === 'input' || range.startCol === table.range.startCol)
      const right = range.startCol === table.range.endCol + 1 && range.startRow >= table.range.startRow && range.endRow <= table.range.endRow
      if (below) endRow = Math.max(endRow, range.endRow)
      if (right) endCol = Math.max(endCol, range.endCol)
    }
    return endRow === table.range.endRow && endCol === table.range.endCol ? [] : [{ table, range: { ...table.range, endRow, endCol } }]
  })
  // Separate unrelated tables may grow in one multi-range paste, but they may
  // not both claim the same new cells or an existing table/pivot/merge.
  for (const plan of plans) {
    const { table: before, range } = plan
    if (before.showHeaderRow) for (let column = before.range.endCol + 1; column <= range.endCol; column++) {
      const header = candidate.sheets.find(sheet => sheet.id === input.sheetId)!.cells[`${range.startRow}:${column}`]
      if (header?.formula) throw new Error('新增表格标题含有公式，请先将标题转换为文字后扩展。')
    }
    const resized = prepareSheetTableConfigMetadata(candidate, { unitId: candidate.id!, sheetId: input.sheetId, tableId: before.id,
      updateRange: { newRange: range } })
    if (before.showHeaderRow) for (let column = before.range.endCol + 1; column <= range.endCol; column++) {
      const key = `${range.startRow}:${column}`, previous = candidate.sheets.find(sheet => sheet.id === input.sheetId)!.cells[key]
      const next = resized.sheets.find(sheet => sheet.id === input.sheetId)!.cells[key]
      if (!wasWritten(range.startRow, column) && hasContent(previous)
        && ['value', 'formula', 'richText', 'image', 'hyperlink', 'sparkline'].some(field => JSON.stringify(previous?.[field as keyof SpreadsheetCell]) !== JSON.stringify(next?.[field as keyof SpreadsheetCell]))) {
        throw new Error('新增表格标题将改写未选中的已有内容，请先显式调整表格范围。')
      }
    }
    Object.assign(candidate, resized)
    const table = requireSheetTable(candidate, before.id, input.sheetId), sheet = candidate.sheets.find(sheet => sheet.id === input.sheetId)!
    result.tableIds.push(table.id)
    if (range.endRow > before.range.endRow) result.addedRanges.push({ startRow: before.range.endRow + 1, endRow: range.endRow, startCol: range.startCol, endCol: before.range.endCol })
    if (range.endCol > before.range.endCol) result.addedRanges.push({ startRow: range.startRow, endRow: range.endRow, startCol: before.range.endCol + 1, endCol: range.endCol })
    const fill = (row: number, column: number, cell: SpreadsheetCell | undefined): boolean => {
      if (wasWritten(row, column) || hasContent(cell)) return false
      const previous = result.calculatedRanges.at(-1)
      if (previous?.startCol === column && previous.endCol === column && previous.endRow + 1 === row) previous.endRow = row
      else result.calculatedRanges.push(pointRange(row, column))
      return true
    }
    if (range.endRow > before.range.endRow) fillSheetTableCalculatedColumns(sheet, table, before.range.endRow + 1, range.endRow, fill)
    // A newly added, otherwise empty data column follows the documented
    // calculated-column entry behavior. The actual input remains authored.
    const entry = input.source === 'input' ? nonemptyWrites[0] : undefined, data = sheetTableDataRows(table)
    let emptyColumn = true
    if (entry?.formula && entry.col > before.range.endCol && entry.row >= data.startRow && entry.row <= data.endRow) {
      for (let row = data.startRow; row <= data.endRow; row++) if (row !== entry.row && hasContent(sheet.cells[`${row}:${entry.col}`])) { emptyColumn = false; break }
    } else emptyColumn = false
    if (entry?.formula && emptyColumn) {
      const column = table.columns[entry.col - table.range.startCol]!
      column.formula = translateFormulaReferenceAreas(entry.formula, data.startRow - entry.row, 0)
      fillSheetTableCalculatedColumns(sheet, { ...table, columns: table.columns.map(peer => peer.id === column.id ? peer : { ...peer, formula: null }) }, data.startRow, data.endRow, fill)
    }
  }
  result.addedRanges = compactSheetClipboardRanges(result.addedRanges)
  result.calculatedRanges = compactSheetClipboardRanges(result.calculatedRanges)
  return result
}

/** Row-major table navigation uses the same visible axes as Canvas. A selected
 * rectangle/multi-selection and Shift+Tab before the first data cell keep the
 * existing sheet selection command. Only forward exhaustion requests a row. */
export function planSheetTableTabNavigation(workbook: WorkbookModel, sheetId: string, selection: SheetTableTabSelection | null | undefined,
  options: { shift?: boolean } = {}): SheetTableTabNavigationPlan | undefined {
  if (options.shift !== undefined && typeof options.shift !== 'boolean') throw new TypeError('表格Tab方向无效。')
  if (!selection?.primary || selection.ranges.length !== 1) return undefined
  const range = normalizeSheetCommandRange(selection.ranges[0]!), point = selection.primary
  if (!sheetRangesEqual(range, pointRange(point.row, point.column))) return undefined
  const sheet = workbook.sheets.find(sheet => sheet.id === sheetId)
  if (!sheet) return undefined
  const table = workbook.tables?.find(table => table.sheetId === sheetId && sheetRangeContainsCell(table.range, point.row, point.column))
  if (!table) return undefined
  const data = sheetTableDataRows(table)
  if (point.row < data.startRow || point.row > data.endRow) return undefined
  const filtered = (workbook.tables ?? []).filter(peer => peer.sheetId === sheetId).flatMap(peer => peer.autoFilter?.filteredRows ?? [])
  const axes = createSheetSelectionAxisIndexes({ ...sheet, rowCount: sheet.rowCount ?? 1_048_576, columnCount: sheet.columnCount ?? 16_384,
    filteredRows: sheet.autoFilter?.filteredRows }, filtered), step = options.shift ? -1 : 1
  const column = axes.columns.nextVisible(point.column + step, step)
  if (column !== undefined && column >= table.range.startCol && column <= table.range.endCol) return { tableId: table.id, nextCell: { row: point.row, column } }
  const first = axes.columns.nextVisible(options.shift ? table.range.endCol : table.range.startCol, step)
  if (first === undefined || first < table.range.startCol || first > table.range.endCol) return undefined
  const row = axes.rows.nextVisible(point.row + step, step)
  if (row !== undefined && row >= data.startRow && row <= data.endRow) return { tableId: table.id, nextCell: { row, column: first } }
  if (options.shift) return undefined
  if (table.range.endRow >= 1_048_575) throw new RangeError('表格Tab追加超出Office行上限。')
  return { tableId: table.id, nextCell: { row: data.endRow + 1, column: first }, append: { index: data.endRow + 1, count: 1 } }
}
