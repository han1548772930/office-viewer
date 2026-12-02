import type { CellRange, SpreadsheetSheet } from '../../domain/model.ts'
import { applyExcelCellView, toExcelCellView } from '../../services/excelViewAdapter.ts'
import { resolveSheetCellStyle, setSheetCellStyleProperties, type SheetStyleContext } from './sheet-style-inheritance.ts'
import { assertSheetRangesEditable, sheetRangeContainsCell } from './sheet-range-command.ts'
import { assertFormulaSpillContentEdit } from './sheet-formula-spill-protection.ts'
import { assertSheetRangeWork, drainSheetRangePlan } from './sheet-range-execution.ts'
import { sheetFormatCellPositions } from './sheet-format-range-positions.ts'
import { convertTextToNumber } from './text-to-number.ts'

export const SHEET_TEXT_TO_NUMBER_COMMAND = 'sheet.command.text-to-number'

/** Convert only stored authors. A full-row or full-sheet selection never materializes blank cells. */
export function* iterateSheetTextToNumberCommand(sheet: SpreadsheetSheet, ranges: readonly CellRange[], region = 'zh-CN',
  date1904 = false, userId = 'local-user', styleContext: SheetStyleContext = {}, currentYear?: number): Generator<number, boolean> {
  if (!ranges.length) return false
  assertSheetRangesEditable(sheet, ranges, userId)
  assertFormulaSpillContentEdit(sheet, ranges)
  const existing = Object.values(sheet.cells)
  assertSheetRangeWork(existing.length, 100_000, '文本转数字超出同步预算，请使用异步文本转换命令。')
  const targets: Array<{ row: number; col: number }> = []
  let processed = 0
  for (const cell of existing) {
    if (++processed % 1024 === 0) yield processed
    if (ranges.some(range => sheetRangeContainsCell(range, cell.row, cell.col))) targets.push({ row: cell.row, col: cell.col })
  }
  let changed = false
  for (const { row, col, duplicate } of sheetFormatCellPositions(targets)) {
    if (++processed % 1024 === 0) yield processed
    if (duplicate) continue
    const previous = sheet.cells[`${row}:${col}`]
    if (!previous) continue
    const style = resolveSheetCellStyle(sheet, row, col, previous, styleContext)
    const view = toExcelCellView({ ...previous, style }), converted = convertTextToNumber(view, { region, date1904, currentYear })
    if (!converted) continue
    const next = applyExcelCellView({ row, col }, converted, previous, { date1904, previousDate1904: date1904, numberFormatLocale: region })
    next.style = style
    if (converted.rawNumberFormat !== undefined && converted.rawNumberFormat !== view.rawNumberFormat) setSheetCellStyleProperties(next, { numberFormat: converted.rawNumberFormat })
    sheet.cells[`${row}:${col}`] = next
    changed = true
  }
  if (processed) yield processed
  return changed
}

export function applySheetTextToNumberCommand(sheet: SpreadsheetSheet, ranges: readonly CellRange[], region = 'zh-CN',
  date1904 = false, userId = 'local-user', styleContext: SheetStyleContext = {}, currentYear?: number): boolean {
  return drainSheetRangePlan(iterateSheetTextToNumberCommand(sheet, ranges, region, date1904, userId, styleContext, currentYear))
}
