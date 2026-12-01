import type { ExcelWorkbookView } from '../../services/excelViewAdapter.ts'

/** Drawing reconciliation must not turn inferred value DTOs into authored cell fields. */
export function retainSheetViewCellValueSources(projected: ExcelWorkbookView, source: ExcelWorkbookView,
  previous: ExcelWorkbookView): void {
  const sources = new Map(source.sheets.map(sheet => [sheet.id, sheet]))
  const baselines = new Map(previous.sheets.map(sheet => [sheet.id, sheet]))
  for (const sheet of projected.sheets) {
    const sourceSheet = sources.get(sheet.id), baseline = baselines.get(sheet.id)
    if (!sourceSheet) continue
    for (const [key, cell] of Object.entries(sourceSheet.cells)) {
      const before = baseline?.cells[key], output = sheet.cells[key]
      if (!output) continue
      // The display projection omits null links, but an authored null must still clear an existing link.
      if (cell.hyperlink === null) output.hyperlink = null
      if (!before || cell.value !== before.value || !Object.is(cell.rawValue, before.rawValue)
        || (cell.formula ?? null) !== (before.formula ?? null) || cell.cachedValue !== before.cachedValue) continue
      for (const field of ['dataType', 'cachedDataType', 'hyperlink'] as const) {
        if (cell[field] === undefined && before[field] === undefined) delete output[field]
      }
    }
  }
}
