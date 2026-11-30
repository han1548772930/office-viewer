import type { CellScalar, SpreadsheetCell, WorkbookModel } from '../domain/model.ts'
import { normalizeSheetCellValueType } from '../domain/sheet-cell-value.ts'
import { readFormulaSpillOwner } from '../features/formula/formula-spill.ts'
import type { FormulaCellAddress } from '../features/formula/formula-types.ts'
import { sheetCellImageToPublicBody, type UniverSheetImageBody } from '../features/sheet-images/sheet-image-public.ts'

export interface FormulaCalculationCellData {
  v: CellScalar
  t?: 1 | 2 | 3 | 4 | null
  p?: UniverSheetImageBody
}
export type FormulaResultMatrix<T> = Record<number, Record<number, T>>
export type IRuntimeUnitDataPrimitiveType = Record<string, Record<string, FormulaResultMatrix<FormulaCalculationCellData | null>> | null>
export type IRuntimeOtherUnitDataType = Record<string, Record<string,
  Record<string, FormulaResultMatrix<Array<Array<FormulaCalculationCellData | null>>>> | null> | null>
export interface FormulaSourceDataItem { f: string; si?: string }
export interface ISetFormulaCalculationResultMutation {
  unitData: IRuntimeUnitDataPrimitiveType
  sourceFormulaData?: Record<string, Record<string, FormulaResultMatrix<FormulaSourceDataItem | null>> | null>
  unitOtherData: IRuntimeOtherUnitDataType
}

function resultCell(cell: SpreadsheetCell | undefined): FormulaCalculationCellData | null {
  if (!cell) return null
  const type = normalizeSheetCellValueType(cell.cachedDataType ?? cell.dataType)
  const t = cell.value === null ? null : type === 'number' || typeof cell.value === 'number' ? 2
    : type === 'boolean' || typeof cell.value === 'boolean' ? 3 : cell.dataType === 'force_string' ? 4 : 1
  const p = sheetCellImageToPublicBody(cell)
  return { v: cell.value, t, ...(p ? { p } : {}) }
}

/** Capture the actual candidate, including cleared spill children. Queued public
 * observers never reconstruct these values from a subsequently edited model. */
export function captureFormulaCalculationResult(workbook: WorkbookModel, cells: readonly FormulaCellAddress[],
  previous?: WorkbookModel): ISetFormulaCalculationResultMutation {
  if (!workbook.id) throw new TypeError('公式结果缺少工作簿标识。')
  const unitData: IRuntimeUnitDataPrimitiveType = Object.create(null)
  const sourceFormulaData: NonNullable<ISetFormulaCalculationResultMutation['sourceFormulaData']> = Object.create(null)
  const unitOtherData: IRuntimeOtherUnitDataType = Object.create(null)
  const sheets = new Map(workbook.sheets.map(sheet => [sheet.id, sheet]))
  const addresses = new Map<string, FormulaCellAddress>()
  for (const cell of cells) addresses.set(`${cell.sheetId}!${cell.row}:${cell.column}`, cell)
  for (const sheet of previous?.sheets ?? []) for (const cell of Object.values(sheet.cells)) {
    if (readFormulaSpillOwner(cell) && !readFormulaSpillOwner(sheets.get(sheet.id)?.cells[`${cell.row}:${cell.col}`])) {
      addresses.set(`${sheet.id}!${cell.row}:${cell.col}`, { sheetId: sheet.id, row: cell.row, column: cell.col })
    }
  }
  for (const address of addresses.values()) {
    const sheet = sheets.get(address.sheetId)
    if (!sheet) continue
    const cell = sheet.cells[`${address.row}:${address.column}`]
    const bySheet = unitData[workbook.id] ??= Object.create(null)
    const matrix = bySheet[address.sheetId] ??= Object.create(null)
    const row = matrix[address.row] ??= Object.create(null)
    row[address.column] = resultCell(cell)
    if (cell?.formula) {
      const sources = sourceFormulaData[workbook.id] ??= Object.create(null)
      const formulaMatrix = sources[address.sheetId] ??= Object.create(null)
      const formulaRow = formulaMatrix[address.row] ??= Object.create(null)
      formulaRow[address.column] = { f: cell.formula }
    }
  }
  return { unitData, unitOtherData, ...(Object.keys(sourceFormulaData).length ? { sourceFormulaData } : {}) }
}
