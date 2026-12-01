import type { CellRange, DocumentModel, SpreadsheetSheet, WorkbookModel } from '../../domain/model'
import type { SheetDrawingRef } from '../../domain/sheet-drawings'
import type { SheetDrawingScene } from '../drawing-groups'
import { canViewProtectedRanges, canViewWorksheetProtection } from '../sheet-protection/range-protection'
import { worksheetHiddenState } from '../sheet-workbench/sheet-worksheet-lifecycle'
import { sheetDrawingRefAffectedRanges } from '../sheet-drawings/sheet-drawing-host'
import { effectiveSheetDrawingProperties } from '../sheet-drawings/sheet-drawing-properties'
import { assertChartReadPermission } from '../charts/services/chart-statistics-service'
import { documentModelForBlockHost } from '../document/services/document-block-host'
import { documentBlockHostId, type DocumentAuxiliaryBlockHost } from '../document/model/document-block-host'
import { sameTarget, textTargets, type DocumentSelection } from '../document/model/document-model'
import { permissionTargetsForSelection, resolveDocumentPermission, type DocumentPermissionContext } from '../document/permissions/document-permissions'
import type { SlicerCanvasControl } from '../slicer/slicer-renderer'

export function historyWorksheetReadable(sheet: SpreadsheetSheet, userId: string): boolean {
  return worksheetHiddenState(sheet) !== 2 && canViewWorksheetProtection(sheet, userId)
}

/** Resolve an initial child view without changing the persisted active sheet or embed target. */
export function historyDefaultWorksheetId(workbook: WorkbookModel, userId: string, preferredId?: string): string {
  const available = workbook.sheets.filter(sheet => worksheetHiddenState(sheet) === 0 && historyWorksheetReadable(sheet, userId))
  return available.find(sheet => sheet.id === (preferredId ?? workbook.activeSheetId))?.id ?? available[0]?.id ?? ''
}

export function historySheetRangeReadable(workbook: WorkbookModel, sheetId: string, range: CellRange, userId: string): boolean {
  const sheet = workbook.sheets.find(item => item.id === sheetId)
  return !!sheet && historyWorksheetReadable(sheet, userId)
    && [range.startRow, range.endRow, range.startCol, range.endCol].every(value => Number.isSafeInteger(value) && value >= 0)
    && range.startRow <= range.endRow && range.startCol <= range.endCol && range.endRow < 1_048_576 && range.endCol < 16_384
    && canViewProtectedRanges(sheet, [range], userId)
}

/** Inspection shares the live scene's inherited visibility, geometry and data
 * permissions. A chart's cached values cannot bypass access to its source. */
export function historyDrawingReadable(workbook: WorkbookModel, sheetId: string, scene: SheetDrawingScene,
  ref: SheetDrawingRef, userId: string): boolean {
  const sheet = workbook.sheets.find(item => item.id === sheetId)
  const object = scene.objects.find(item => item.ref.kind === ref.kind && item.ref.id === ref.id)
  if (!sheet || !historyWorksheetReadable(sheet, userId) || !object || object.available === false
    || effectiveSheetDrawingProperties(scene, ref).visible === false) return false
  const ranges = sheetDrawingRefAffectedRanges(workbook, sheetId, [ref])
  if (!ranges.length || !canViewProtectedRanges(sheet, ranges, userId)) return false
  if (ref.kind === 'chart') {
    const chart = workbook.charts?.find(item => item.id === ref.id && item.sheetId === sheetId)
    if (!chart) return false
    try { assertChartReadPermission(workbook, chart, userId) } catch { return false }
  }
  return true
}

export function historyDocumentSelectionReadable(model: DocumentModel, selection: DocumentSelection,
  host: DocumentAuxiliaryBlockHost | undefined, context: DocumentPermissionContext): boolean {
  try {
    const scoped = host ? documentModelForBlockHost(model, host) : model
    const targets = textTargets(scoped)
    if (!selection.tableSelection && (!targets.some(target => sameTarget(target, selection.anchor))
      || !targets.some(target => sameTarget(target, selection.focus)))) return false
    const permissionTargets = permissionTargetsForSelection(scoped, selection)
    if (host) permissionTargets.push({ scope: 'entity', id: documentBlockHostId(host) })
    return resolveDocumentPermission(model.permissionRules ?? [], context, 'view', permissionTargets).allowed
  } catch { return false }
}

export function historySlicerPageStart(control: SlicerCanvasControl | undefined, direction: -1 | 1): number | undefined {
  const window = control?.memberWindow
  if (!window || control?.dataStatus?.pending || control?.dataStatus?.error || !window.items.length || !window.total) return undefined
  if (direction < 0) return window.start > 0 ? Math.max(0, window.start - window.items.length) : undefined
  const end = window.start + window.items.length
  return end < window.total ? end : undefined
}
