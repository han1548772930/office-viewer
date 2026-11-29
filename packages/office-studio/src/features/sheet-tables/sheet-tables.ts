import { randomId } from '../../api/model-utils.ts'
import type { CellRange, SheetTableModel, SpreadsheetSheet, WorkbookModel } from '../../domain/model.ts'
import { normalizeSheetCellValueType } from '../../domain/sheet-cell-value.ts'

export interface CreateSheetTableInput {
  sheetId: string
  range: CellRange
  name: string
  id?: string
  columnPrefix?: string
  showHeaderRow?: boolean
  showTotalsRow?: boolean
}

export function createSheetTable(workbook: WorkbookModel, input: CreateSheetTableInput): WorkbookModel {
  const sheet = requireSheet(workbook, input.sheetId)
  validateRange(input.range)
  const showHeaderRow = input.showHeaderRow ?? true, showTotalsRow = input.showTotalsRow ?? false
  if (input.range.endRow - input.range.startRow + 1 < Math.max(1, Number(showHeaderRow) + Number(showTotalsRow))) throw new RangeError('The table range cannot contain its header and totals rows')
  if (sheet.mergedRanges.some(range => input.range.startRow <= range.endRow && input.range.endRow >= range.startRow
    && input.range.startCol <= range.endCol && input.range.endCol >= range.startCol)) {
    throw new RangeError('A table cannot intersect merged cells')
  }
  if (workbook.tables?.some(table => table.name.toLocaleLowerCase() === input.name.trim().toLocaleLowerCase())) {
    throw new RangeError('Table names must be unique in a workbook')
  }
  const tableName = input.name.trim()
  if (!isSheetTableName(tableName)) {
    throw new TypeError('Table name must start with a letter or underscore and contain only letters, numbers, underscores, or periods')
  }
  const table: SheetTableModel = {
    id: input.id ?? randomId('table'),
    name: tableName,
    sheetId: sheet.id,
    range: { ...input.range },
    columns: readUniqueHeaders(sheet, input.range, input.columnPrefix),
    showHeaderRow,
    showTotalsRow,
    styleName: 'table-default-0',
  }
  ensureNoOverlap(workbook.tables ?? [], table)
  return { ...workbook, tables: [...(workbook.tables ?? []), table], modified: true }
}

export function resizeSheetTable(workbook: WorkbookModel, tableId: string, range: CellRange): WorkbookModel {
  validateRange(range)
  const table = requireTable(workbook, tableId)
  if (range.endRow <= range.startRow) throw new RangeError('A table needs a header row and at least one data row')
  if (range.endCol - range.startCol + 1 !== table.columns.length) {
    throw new RangeError('Resizing a table cannot change its column count')
  }
  const next = { ...table, range: { ...range } }
  ensureNoOverlap(workbook.tables ?? [], next, tableId)
  return replaceTable(workbook, next)
}

export function setSheetTableTotalsRow(workbook: WorkbookModel, tableId: string, visible: boolean): WorkbookModel {
  const table = requireTable(workbook, tableId)
  if (table.showTotalsRow === visible) return workbook
  return replaceTable(workbook, { ...table, showTotalsRow: visible })
}

export function deleteSheetTable(workbook: WorkbookModel, tableId: string): WorkbookModel {
  const tables = workbook.tables ?? []
  if (!tables.some(table => table.id === tableId)) return workbook
  return { ...workbook, tables: tables.filter(table => table.id !== tableId), modified: true }
}

export function validateSheetTableName(name: string): void {
  if (!isSheetTableName(name.trim())) {
    throw new TypeError('Invalid table name')
  }
}

export function isSheetTableName(name: string): boolean {
  return /^[\p{L}_][\p{L}\p{M}\p{N}_.]*$/u.test(name) && !['r', 'c'].includes(name.toLocaleLowerCase())
}

function requireSheet(workbook: WorkbookModel, sheetId: string): SpreadsheetSheet {
  const sheet = workbook.sheets.find(candidate => candidate.id === sheetId)
  if (!sheet) throw new RangeError(`Unknown worksheet: ${sheetId}`)
  return sheet
}

function requireTable(workbook: WorkbookModel, tableId: string): SheetTableModel {
  const table = workbook.tables?.find(candidate => candidate.id === tableId)
  if (!table) throw new RangeError(`Unknown table: ${tableId}`)
  return table
}

function validateRange(range: CellRange): void {
  if (![range.startRow, range.startCol, range.endRow, range.endCol].every(Number.isSafeInteger) ||
      range.startRow < 0 || range.startCol < 0 || range.endRow < range.startRow || range.endCol < range.startCol) {
    throw new RangeError('Invalid table range')
  }
}

function readUniqueHeaders(sheet: SpreadsheetSheet, range: CellRange, columnPrefix?: string): SheetTableModel['columns'] {
  const used = new Set<string>()
  return Array.from({ length: range.endCol - range.startCol + 1 }, (_, offset) => {
    const cell = sheet.cells[`${range.startRow}:${range.startCol + offset}`]
    const type = normalizeSheetCellValueType(cell?.formula ? cell.cachedDataType : cell?.dataType)
    const rawName = cell?.richText ? cell.richText.map(run => run.text).join('')
      : type === 'boolean' || type !== 'text' && typeof cell?.value === 'boolean' ? cell?.value ? 'TRUE' : 'FALSE'
        : String(cell?.value ?? '')
    const base = rawName.trim() || (columnPrefix === undefined ? `Column${offset + 1}` : `${columnPrefix} ${offset + 1}`)
    let name = base
    for (let suffix = 2; used.has(name.toLocaleLowerCase()); suffix += 1) {
      const ending = `_${suffix}`, prefix = base.slice(0, 255 - ending.length).replace(/[\uD800-\uDBFF]$/, '')
      name = `${prefix}${ending}`
    }
    used.add(name.toLocaleLowerCase())
    return { id: randomId('column'), name }
  })
}

function ensureNoOverlap(tables: readonly SheetTableModel[], candidate: SheetTableModel, excludingId?: string): void {
  const overlaps = tables.some(table => table.id !== excludingId && table.sheetId === candidate.sheetId &&
    candidate.range.startRow <= table.range.endRow && candidate.range.endRow >= table.range.startRow &&
    candidate.range.startCol <= table.range.endCol && candidate.range.endCol >= table.range.startCol)
  if (overlaps) throw new RangeError('Tables cannot overlap on a worksheet')
}

function replaceTable(workbook: WorkbookModel, next: SheetTableModel): WorkbookModel {
  return { ...workbook, tables: (workbook.tables ?? []).map(table => table.id === next.id ? next : table), modified: true }
}
