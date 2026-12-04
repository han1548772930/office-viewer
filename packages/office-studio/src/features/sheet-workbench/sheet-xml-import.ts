import { createCell, type CellRange, type SpreadsheetCell, type SpreadsheetSheet } from '../../domain/model.ts'
import { clearSpreadsheetCellContent } from './sheet-clear-command.ts'
import { assertSheetCommandRanges, assertSheetRangesEditable, sheetRangeContainsCell, sheetRangesIntersect } from './sheet-range-command.ts'
import { assertFormulaSpillContentEdit, sheetFormulaSpillRanges } from './sheet-formula-spill-protection.ts'
import type { SheetTextImportPreview } from './sheet-text-import.ts'
import { setSheetCellStyleProperties } from './sheet-style-inheritance.ts'

export const SHEET_XML_IMPORT_MAX_BYTES = 16 * 1024 * 1024
export const SHEET_XML_IMPORT_MAX_CELLS = 250_000
export interface SheetXmlImportPlan { range: CellRange; affected: CellRange[]; source: SpreadsheetSheet; preview: SheetTextImportPreview }
export interface SheetXmlImportResult { changed: boolean; sheetId: string; range: CellRange; rowCount: number; columnCount: number }

/** Model preparation is cooperative and independent of a mounted workbench. */
export async function planSheetXmlImport(target: SpreadsheetSheet, source: SpreadsheetSheet, origin: CellRange, current: (ranges?: readonly CellRange[]) => void): Promise<SheetXmlImportPlan> {
  current()
  const height = source.metadata?.xmlDataExtent as { rows?: number; columns?: number } | undefined
  // Normalized parser sheets have a minimum viewport size. The authored XML
  // rectangle is retained separately so import never clears that viewport.
  const rows = height?.rows, columns = height?.columns
  if (!Number.isSafeInteger(rows) || !Number.isSafeInteger(columns) || !rows || !columns || rows < 1 || columns < 1
    || rows > 1_048_576 || columns > 16_384 || rows * columns > SHEET_XML_IMPORT_MAX_CELLS) throw new Error('XML 导入结果的尺寸或预算无效。')
  const range = { startRow: origin.startRow, endRow: origin.startRow + rows - 1, startCol: origin.startCol, endCol: origin.startCol + columns - 1 }
  assertSheetCommandRanges([range])
  if (target.chartSheet || target.mergedRanges.some(merge => sheetRangesIntersect(merge, range))) throw new Error('XML 导入目标不能包含图表工作表或合并单元格。')
  const affected = [range, ...sheetFormulaSpillRanges(target).filter(spill => sheetRangeContainsCell(range, spill.startRow, spill.startCol))]
  current(affected)
  let overwriteCount = 0, work = 0
  for (const key in target.cells) {
    const cell = target.cells[key]!
    if (sheetRangeContainsCell(range, cell.row, cell.col) && (cell.formula || cell.value != null && cell.value !== '' || cell.richText?.some(run => run.text) || cell.image || cell.metadata?.publicBody)) overwriteCount++
    if (++work % 4096 === 0) { await new Promise<void>(resolve => setTimeout(resolve, 0)); current(affected) }
  }
  const previewRows = Array.from({ length: Math.min(rows, 20) }, (_, row) => Array.from({ length: Math.min(columns, 12) }, (_, column) => {
    const cell = source.cells[`${row}:${column}`]
    return String(cell?.display ?? cell?.value ?? '').slice(0, 4096)
  }))
  current(affected)
  return { source, range, affected, preview: { range, rowCount: rows, columnCount: columns, cellCount: rows * columns, overwriteCount, rows: previewRows } }
}

function importedCell(previous: SpreadsheetCell | undefined, source: SpreadsheetCell | undefined, row: number, col: number, date1904: boolean): SpreadsheetCell {
  const cell = clearSpreadsheetCellContent(previous ?? createCell(row, col, null))
  if (cell.metadata) {
    for (const key of ['publicCustomMetadata', 'publicTableValueNull', 'publicTableValueMissing', 'tableCalculatedColumn', 'nativeFormula',
      'unresolvedNativeFormula', 'formulaHyperlink', 'formulaImage', 'chartDependencyDateSource', 'xmlDataDate1900']) delete cell.metadata[key]
    if (!Object.keys(cell.metadata).length) cell.metadata = undefined
  }
  let value = source?.value ?? null
  if (typeof value === 'number' && source?.metadata?.xmlDataDate1900 === true && date1904) {
    value -= value < 60 ? 1461 : 1462
  }
  const result = { ...cell, value, formula: null, display: source?.display ?? '',
    dataType: source?.dataType ?? 'blank', cachedDataType: null }
  const numberFormat = source?.authoredStyle?.numberFormat
  if (typeof numberFormat === 'string') setSheetCellStyleProperties(result, { numberFormat })
  return result
}

/** A single candidate mutation preserves target formatting and clears holes. */
export function applySheetXmlImport(target: SpreadsheetSheet, plan: SheetXmlImportPlan, userId: string, date1904 = false): void {
  assertSheetRangesEditable(target, plan.affected, userId)
  assertFormulaSpillContentEdit(target, [plan.range])
  const imported = { version: 1, range: { ...plan.range }, source: plan.source.metadata?.xmlDataSource }
  const extent = target.metadata?.xmlDataExtent as { rows?: number; columns?: number } | undefined
  const originalSource = typeof target.metadata?.xmlDataSource === 'string' && extent?.rows && extent.columns
    ? [{ version: 1, source: target.metadata.xmlDataSource, range: { startRow: 0, startCol: 0, endRow: extent.rows - 1, endCol: extent.columns - 1 } }] : []
  const previous = target.metadata?.xmlDataImports ?? (target.metadata?.xmlDataImport ? [target.metadata.xmlDataImport] : originalSource)
  if (!Array.isArray(previous) || previous.length >= 4096 || typeof imported.source !== 'string'
    || [...previous, imported].reduce((bytes, entry) => bytes + (typeof entry?.source === 'string' ? entry.source.length * 3 : Infinity), 0) > 64 * 1024 * 1024) {
    throw new RangeError('XML 导入来源累计超过保存预算。')
  }
  for (const key of Object.keys(target.cells)) {
    const cell = target.cells[key]!
    if (sheetRangeContainsCell(plan.range, cell.row, cell.col)) target.cells[key] = importedCell(cell,
      plan.source.cells[`${cell.row - plan.range.startRow}:${cell.col - plan.range.startCol}`], cell.row, cell.col, date1904)
  }
  for (const source of Object.values(plan.source.cells)) {
    const row = source.row + plan.range.startRow, col = source.col + plan.range.startCol
    if (!sheetRangeContainsCell(plan.range, row, col) || source.formula) throw new Error('XML 解析结果包含范围外单元格或意外公式。')
    const key = `${row}:${col}`
    target.cells[key] = importedCell(target.cells[key], source, row, col, date1904)
  }
  target.rowCount = Math.max(target.rowCount ?? 0, plan.range.endRow + 1)
  target.columnCount = Math.max(target.columnCount ?? 0, plan.range.endCol + 1)
  target.metadata = { ...target.metadata, xmlDataImport: imported, xmlDataImports: [...previous, imported] }
}
