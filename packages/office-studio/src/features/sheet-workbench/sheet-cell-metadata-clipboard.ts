import type { CellRange, SpreadsheetCell, WorkbookModel } from '../../domain/model.ts'
import type { SheetClipboardSnapshot } from './sheet-clipboard-types.ts'
import type { NativeCellMetadataCatalog } from '../formula/native-cell-metadata.ts'
import { normalizeNativeCellMetadataBinding } from '../formula/native-cell-metadata.ts'
import { canViewProtectedRanges, canViewWorksheetProtection } from '../sheet-protection/range-protection.ts'
import { nativeFormulaHidden } from '../sheet-protection/sheet-native-capabilities.ts'

/** Opaque native tables can share records with cells outside the selected rectangle.
 * The complete source is copied only while those original worksheet owners are readable. */
export function nativeCellMetadataCopyReads(workbook: WorkbookModel, catalog: NativeCellMetadataCatalog | undefined,
  retainedSources?: readonly string[]): Array<{ sheetId: string; range: CellRange }> {
  if (!catalog || retainedSources?.length === 0) return []
  return workbook.sheets.map(sheet => ({ sheetId: sheet.id, range: { startRow: 0, startCol: 0,
    endRow: Math.max(0, (sheet.rowCount ?? 1_048_576) - 1), endCol: Math.max(0, (sheet.columnCount ?? 16_384) - 1) } }))
}

export function assertNativeCellMetadataCopyAccess(workbook: WorkbookModel, catalog: NativeCellMetadataCatalog | undefined,
  userId: string, retainedSources?: readonly string[]): void {
  const ids = new Set(retainedSources ?? catalog?.sources.map(source => source.id) ?? [])
  for (const scope of nativeCellMetadataCopyReads(workbook, catalog, retainedSources)) {
    const sheet = workbook.sheets.find(sheet => sheet.id === scope.sheetId)!
    if (!canViewWorksheetProtection(sheet, userId) || !canViewProtectedRanges(sheet, [scope.range], userId)) {
      throw new Error('共享的原生元数据包含当前不可读取的工作表或范围。')
    }
    for (const cell of Object.values(sheet.cells)) {
      const binding = normalizeNativeCellMetadataBinding(cell.metadata?.nativeCellMetadata)
      if (binding && ids.has(binding.sourceId) && nativeFormulaHidden(workbook, sheet, cell.row, cell.col)) {
        throw new Error('共享的原生元数据属于受保护的隐藏公式。')
      }
    }
  }
}

/** Saved totals cells travel with their selected tables and use the same catalog. */
export function* sheetClipboardNativeMetadataCells(snapshot: Pick<SheetClipboardSnapshot, 'cells' | 'workbookResources'>): Generator<SpreadsheetCell> {
  yield* Object.values(snapshot.cells)
  for (const table of snapshot.workbookResources?.tables ?? []) {
    for (const saved of Object.values(table.totalsRowSource?.columns ?? {})) yield saved.cell
  }
}
