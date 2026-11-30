import { createBlankWorkbook } from '../../domain/model.ts'
import type { WorkbookModel } from '../../domain/model.ts'
import { applyExcelWorkbookView, cellKey, parseCellKey, toExcelCellView } from '../../services/excelViewAdapter.ts'
import type { ExcelWorkbookView } from '../../services/excelViewAdapter.ts'
import { recalculateWorkbookFormulas } from '../formula/formula-engine.ts'
import type { FormulaEngineDiagnostic, FormulaEvaluationOptions, FormulaRecalculationResult } from '../formula/formula-types.ts'
import { readFormulaSpillOwner } from '../formula/formula-spill.ts'

export interface SheetViewRecalculationResult {
  workbook: ExcelWorkbookView
  diagnostics: FormulaEngineDiagnostic[]
}

/** Preserve explicitly typed values when a standalone view has no previous domain model. */
function seedRawValues(workbook: WorkbookModel, view: ExcelWorkbookView): WorkbookModel {
  return {
    ...workbook,
    sheets: workbook.sheets.map(sheet => {
      const source = view.sheets.find(candidate => candidate.id === sheet.id)
      if (!source) return sheet
      const cells = { ...sheet.cells }
      for (const [address, cell] of Object.entries(source.cells)) {
        if (cell.rawValue === undefined || (!cell.formula && String(cell.rawValue ?? '') !== cell.value)) continue
        const position = parseCellKey(address)
        const key = position ? `${position.row}:${position.col}` : ''
        const converted = cells[key]
        if (converted) cells[key] = { ...converted, value: cell.rawValue }
      }
      return { ...sheet, cells }
    }),
  }
}

/**
 * The workbench uses the domain formula engine, not a second UI evaluator.
 * Formula roots and calculated spill children use one domain result. Author
 * formats and resources remain those of the view; stale children are cleared.
 */
export function recalculateSheetViewFormulas(view: ExcelWorkbookView, original?: WorkbookModel, options: FormulaEvaluationOptions = {}): SheetViewRecalculationResult {
  const { workbook, baseline } = prepareSheetViewFormulaModels(view, original, options.numberFormatLocale)
  return projectSheetViewFormulaResult(view, recalculateWorkbookFormulas(workbook, baseline, options))
}
/** Shared author conversion for Studio candidates and detached controlled views. */
export function prepareSheetViewFormulaModels(view: ExcelWorkbookView, original?: WorkbookModel, region?: string): { workbook: WorkbookModel; baseline: WorkbookModel } {
  const baseline = original ?? seedRawValues(applyExcelWorkbookView(createBlankWorkbook(), view, region), view)
  return { baseline, workbook: original ? applyExcelWorkbookView(original, view, region) : baseline }
}
export function projectSheetViewFormulaResult(view: ExcelWorkbookView, result: Pick<FormulaRecalculationResult, 'workbook' | 'diagnostics'>): SheetViewRecalculationResult {
  const preservedCaches = new Set(result.diagnostics
    .filter(diagnostic => diagnostic.code === 'FORMULA_UNSUPPORTED_CACHE_PRESERVED')
    .map(diagnostic => `${diagnostic.cell.sheetId}!${diagnostic.cell.row}:${diagnostic.cell.column}`))
  let workbookChanged = false
  const sheets = view.sheets.map(sheet => {
    const computed = result.workbook.sheets.find(candidate => candidate.id === sheet.id)
    if (!computed) return sheet
    const cells = { ...sheet.cells }
    let changed = false
    const addresses = new Set(Object.entries(sheet.cells).filter(([, cell]) => cell.formula || cell.metadata?.formulaSpillOwner
      || cell.metadata?.formulaPresentation).map(([address]) => address))
    for (const cell of Object.values(computed.cells)) if (readFormulaSpillOwner(cell)) addresses.add(cellKey(cell.row, cell.col))
    for (const address of addresses) {
      const cell = sheet.cells[address]
      const position = parseCellKey(address)
      if (!position) continue
      const key = `${position.row}:${position.col}`
      const calculated = computed.cells[key]
      if (!calculated) continue
      const source = cell ?? toExcelCellView(calculated)
      const preserved = preservedCaches.has(`${sheet.id}!${key}`)
      const unchangedValue = source.rawValue !== undefined && source.rawValue === calculated.value
      const display = (preserved || unchangedValue) && source.cachedValue !== undefined ? source.cachedValue : calculated.display
      const cachedValue = calculated.formula ? display : undefined
      const value = calculated.formula ? source.value : calculated.value === null ? '' : String(calculated.value)
      if (cell && source.value === value && source.cachedValue === cachedValue && source.rawValue === calculated.value && source.displayValue === display
        && source.dataType === calculated.dataType && source.cachedDataType === calculated.cachedDataType
        && JSON.stringify(source.metadata) === JSON.stringify(calculated.metadata)) continue
      cells[address] = { ...source, value, formula: calculated.formula ?? undefined, cachedValue, rawValue: calculated.value, displayValue: display,
        dataType: calculated.dataType, cachedDataType: calculated.cachedDataType, metadata: calculated.metadata }
      changed = true
    }
    if (!changed && computed.rowCount === sheet.rowCount && computed.columnCount === sheet.columnCount) return sheet
    workbookChanged = true
    return { ...sheet, cells, rowCount: computed.rowCount ?? sheet.rowCount, columnCount: computed.columnCount ?? sheet.columnCount }
  })
  return { workbook: workbookChanged ? { ...view, sheets } : view, diagnostics: result.diagnostics }
}
