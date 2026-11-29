import { createCell, type SheetTableModel, type SpreadsheetCell, type SpreadsheetSheet, type WorkbookModel } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { readFormulaSheetQualifier, translateFormulaReferenceAreas } from '../formula/formula-reference-areas.ts'
import { readFormulaStructuredSpecifier } from '../formula/formula-structured-references.ts'
import { assertSheetTableCommandContext } from './sheet-table-create.ts'
import { requireSheetTable, sheetTableDataRows, type SheetTableFilterTarget } from './sheet-table-filter.ts'

export const SHEET_TABLE_CALCULATED_COLUMN_COMMAND = 'sheet.command.set-table-config'
export interface SheetTableCalculatedColumnInput extends SheetTableFilterTarget {
  calculatedColumn: { columnId: string; formula: string; formulaIsArray?: boolean }
}
export function sheetTableCalculatedColumnInput(value: unknown): SheetTableCalculatedColumnInput {
  assertSheetTableCommandContext(value)
  if (Object.keys(value).some(key => !['unitId', 'tableId', 'sheetId', 'subUnitId', 'calculatedColumn', 'expectedRevision',
    'expectedHistoryGeneration', 'expectedUserId', 'host'].includes(key))) throw new TypeError('计算列命令不能同时包含结构或其他配置。')
  if (typeof value.unitId !== 'string' || !value.unitId.trim() || !('tableId' in value) || typeof value.tableId !== 'string' || !value.tableId.trim()
    || !('calculatedColumn' in value) || !value.calculatedColumn || typeof value.calculatedColumn !== 'object' || Array.isArray(value.calculatedColumn)) throw new TypeError('计算列目标无效。')
  const column = value.calculatedColumn
  if (Object.keys(column).some(key => !['columnId', 'formula', 'formulaIsArray'].includes(key)) || !('columnId' in column)
    || typeof column.columnId !== 'string' || !column.columnId.trim() || !('formula' in column) || typeof column.formula !== 'string') throw new TypeError('计算列标识或公式无效。')
  const array = 'formulaIsArray' in column ? column.formulaIsArray : undefined, formula = column.formula.trim()
  if (formula === '=' || formula.length > 32_768 || /[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/.test(formula)
    || array !== undefined && typeof array !== 'boolean') throw new TypeError('计算列公式或数组标记无效。')
  return { unitId: value.unitId, tableId: value.tableId, sheetId: value.sheetId, subUnitId: value.subUnitId,
    calculatedColumn: { columnId: column.columnId, formula: formula && !formula.startsWith('=') ? `=${formula}` : formula,
      ...(typeof array === 'boolean' ? { formulaIsArray: array } : {}) },
    expectedRevision: value.expectedRevision, expectedHistoryGeneration: value.expectedHistoryGeneration, expectedUserId: value.expectedUserId, host: value.host }
}

/** Bind implicit table references before copying down. Strings, sheet names,
 * escaped headers and external workbook prefixes retain their original text. */
export function normalizeSheetTableCalculatedFormula(formula: string, tableName: string): string {
  const source = formula.trim().startsWith('=') ? formula.trim() : `=${formula.trim()}`
  let result = '', cursor = 0, index = 0
  while (index < source.length) {
    if (source[index] === '"') {
      index++
      while (index < source.length) { if (source[index++] !== '"') continue; if (source[index] === '"') { index++; continue }; break }
      continue
    }
    const qualifier = readFormulaSheetQualifier(source, index), start = qualifier?.end ?? index
    const name = /^[\p{L}_\\][\p{L}\p{M}\p{N}_.\\]*/u.exec(source.slice(start))?.[0]
    const nameEnd = start + (name?.length ?? 0), bracket = name ? nameEnd + (/^\s*/.exec(source.slice(nameEnd))?.[0].length ?? 0) : start
    const parsed = readFormulaStructuredSpecifier(source, bracket)
    if (parsed) {
      const external = qualifier?.external || qualifier?.threeDimensional || /[\]!]/.test(source.slice(0, index).trimEnd().at(-1) ?? '')
      const suffix = source.slice(parsed.end), externalPrefix = !name && (/^\s*!/.test(suffix) || /^\s*[\p{L}_\\][\p{L}\p{M}\p{N}_.\\]*\s*\[/u.test(suffix))
      if (!external && !externalPrefix) {
        const body = parsed.specifier.slice(1, -1), columns = body.slice(1)
        const specifier = body.startsWith('@') ? `[[#This Row],${columns.startsWith('[') ? columns : `[${columns}]`}]` : parsed.specifier
        result += source.slice(cursor, bracket) + (name ? '' : tableName) + specifier; cursor = parsed.end
      }
      index = parsed.end; continue
    }
    if (name) { index = nameEnd; continue }
    if (qualifier) { index = qualifier.end; continue }
    if (source[index] === "'") {
      index++
      while (index < source.length) { if (source[index++] !== "'") continue; if (source[index] === "'") { index++; continue }; break }
    } else index++
  }
  return result + source.slice(cursor)
}

/** Mutates only a detached command candidate. The shared planner invokes this
 * before validation and permission checks so inserted formulas join one undo. */
export function fillSheetTableCalculatedColumns(sheet: SpreadsheetSheet, table: SheetTableModel, startRow: number, endRow: number,
  shouldFill: (row: number, column: number, cell: SpreadsheetCell | undefined) => boolean = () => true): void {
  const rows = sheetTableDataRows(table), first = Math.max(rows.startRow, startRow), last = Math.min(rows.endRow, endRow)
  if (first > last) return
  for (const [index, column] of table.columns.entries()) {
    if (!column.formula?.trim()) continue
    const base = normalizeSheetTableCalculatedFormula(column.formula, table.name), col = table.range.startCol + index
    for (let row = first; row <= last; row++) {
      if (!shouldFill(row, col, sheet.cells[`${row}:${col}`])) continue
      const key = `${row}:${col}`, original = sheet.cells[key] ?? createCell(row, col, null)
      const formula = translateFormulaReferenceAreas(base, row - rows.startRow, 0), metadata = { ...original.metadata }
      for (const key of ['formulaError', 'chartDependencyFormulaSource', 'chartDependencyDateSource', 'tableCalculatedColumn', 'nativeFormula']) delete metadata[key]
      metadata.tableCalculatedColumn = { tableId: table.id, columnId: column.id, formula, formulaIsArray: column.formulaIsArray === true }
      if (column.formulaIsArray) metadata.nativeFormula = { type: 'array', formula }
      sheet.cells[key] = { ...original, value: null, formula, display: '', dataType: 'formula', cachedDataType: null, richText: undefined, metadata }
    }
  }
}

export function prepareSheetTableCalculatedColumn(workbook: WorkbookModel, raw: SheetTableCalculatedColumnInput): WorkbookModel {
  const input = sheetTableCalculatedColumnInput(raw), candidate = cloneModel(workbook)
  if (input.unitId !== candidate.id) throw new RangeError('计算列目标工作簿不一致。')
  const table = requireSheetTable(candidate, input.tableId, input.sheetId ?? input.subUnitId)
  const sheet = candidate.sheets.find(sheet => sheet.id === table.sheetId), column = table.columns.find(column => column.id === input.calculatedColumn.columnId)
  if (!sheet || !column) throw new RangeError('计算列不属于目标表格。')
  column.formula = input.calculatedColumn.formula
  if (column.formula) column.formulaIsArray = input.calculatedColumn.formulaIsArray ?? column.formulaIsArray
  else delete column.formulaIsArray
  if (column.formula) {
    const rows = sheetTableDataRows(table)
    // Only the configured column is filled; authored values in peer columns remain intact.
    fillSheetTableCalculatedColumns(sheet, { ...table, columns: table.columns.map(peer => peer.id === column.id ? peer : { ...peer, formula: null }) }, rows.startRow, rows.endRow)
  }
  return candidate
}
