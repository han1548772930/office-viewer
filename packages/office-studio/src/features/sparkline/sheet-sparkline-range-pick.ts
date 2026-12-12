import type { GridRange } from '../../rendering/spreadsheet/layout.ts'
import type { SheetFormulaReferenceGuide } from '../sheet-workbench/sheet-formula-reference-pick.ts'
import { expandSheetMergedCommandRange } from '../sheet-workbench/sheet-range-command.ts'
import { sparklinePanelOwnerCurrent, type SparklinePanelOwner } from './sparkline-panel-state.ts'
import { parseSparklineRangeList, parseSparklineReference, sparklineRangeString } from './sparkline-reference.ts'
import { parseSparklineSourceList } from './sparkline-source.ts'

export type SparklineRangeField = 'sourceText' | 'targetText'

/** Resolve the hit on the captured sheet, including every merged cell covered by the gesture. */
export function sparklinePickAddress(owner: SparklinePanelOwner, field: SparklineRangeField, hit: GridRange, item: boolean): string | undefined {
  try {
    if (!sparklinePanelOwnerCurrent(owner)) return
    const { studio, target: { workbookId, sheetId } } = owner
    const sheet = studio.getWorkbookModel(workbookId)?.sheets.find(candidate => candidate.id === sheetId)
    if (!sheet || sheet.visible === false) return
    const range = expandSheetMergedCommandRange(sheet, hit)
    const rows = range.startRow !== range.endRow, columns = range.startCol !== range.endCol
    if (item && (field === 'targetText' ? rows || columns : rows && columns)) return
    studio.assertCanViewWorksheet(workbookId, sheetId)
    studio.assertCanViewRange(workbookId, sheetId, range)
    if (field === 'targetText') studio.assertCanEditRange(workbookId, sheetId, range)
    return sparklineRangeString(range)
  } catch { return }
}

/** Preserve named sources, absolute addresses and quoted sheet names on additive selection. */
export function sparklinePickedText(text: string, address: string, append: boolean): string {
  return append && text.trim() ? `${text.trim()}; ${address}` : address
}

export function sparklinePickGuides(owner: SparklinePanelOwner, field: SparklineRangeField, text: string): SheetFormulaReferenceGuide[] {
  try {
    const sheet = owner.studio.getWorkbookModel(owner.target.workbookId)?.sheets.find(candidate => candidate.id === owner.target.sheetId)
    if (!sheet) return []
    const entries = field === 'sourceText' ? parseSparklineSourceList(text) : parseSparklineRangeList(text)
    return entries.flatMap((entry, source) => {
      const ref = parseSparklineReference(entry)
      if (!ref || ref.sheetName !== undefined && ref.sheetName !== sheet.id && ref.sheetName.toLowerCase() !== sheet.name.toLowerCase()) return []
      const { startRow, endRow, startCol: startColumn, endCol: endColumn } = ref.range
      const range = { startRow, endRow, startColumn, endColumn }
      return sparklinePickAddress(owner, field, range, false) ? [{ source, range }] : []
    })
  } catch { return [] } // A partially typed reference has no drawable footprint yet.
}
