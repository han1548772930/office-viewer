import { nativeSheetRestriction } from '../../domain/sheet-native-protection.ts'
import type { CellRange, PivotTableModel, WorkbookModel } from '../../domain/model.ts'
import type { SheetDrawingRef } from '../../domain/sheet-drawings.ts'
import type { SheetSlicerInsertTarget, SheetSlicerResolvedTarget } from '../../api/sheet-slicer-ui-commands.ts'
import type { GridViewport, SpreadsheetGeometry } from '../../rendering/spreadsheet/layout.ts'
import type { SlicerPanelPivot } from '../slicer/slicer-panel-state.ts'
import { canEditWorksheetProtection, canViewProtectedRanges, canViewWorksheetProtection } from '../sheet-protection/range-protection.ts'

export type SheetSlicerInsertSource = Pick<SlicerPanelPivot, 'kind' | 'id' | 'sheetId'>

function containsPoint(range: CellRange, row: number, column: number): boolean {
  return row >= range.startRow && row <= range.endRow && column >= range.startCol && column <= range.endCol
}

function canReadPivot(model: WorkbookModel, pivot: PivotTableModel, userId: string): boolean {
  const sheet = model.sheets.find(candidate => candidate.id === pivot.source.subUnitId)
  const host = model.sheets.find(candidate => candidate.id === pivot.anchor.subUnitId)
  return Boolean(sheet && host && canViewWorksheetProtection(sheet, userId) && canViewWorksheetProtection(host, userId)
    && canViewProtectedRanges(sheet, [pivot.source.range], userId))
}

/** Mirrors sheets-slicer-ui rn: drawings take priority over the underlying cell selection. */
export function resolveSheetSlicerInsertSource(model: WorkbookModel, sheetId: string,
  ranges: readonly CellRange[], drawings: readonly SheetDrawingRef[], userId: string): SheetSlicerInsertSource | undefined {
  const sheet = model.sheets.find(candidate => candidate.id === sheetId)
  if (!sheet || !canViewWorksheetProtection(sheet, userId)) return undefined
  if (drawings.length) {
    const drawing = drawings.length === 1 ? drawings[0] : undefined
    if (drawing?.kind !== 'chart') return undefined
    const chart = model.charts?.find(candidate => candidate.id === drawing.id && candidate.sheetId === sheetId)
    if (!chart) return undefined
    const pivot = chart.pivotTableId ? model.pivotTables?.find(candidate => candidate.id === chart.pivotTableId) : chart.ownedPivot
    if (!pivot || !canReadPivot(model, pivot, userId)) return undefined
    return chart.pivotTableId ? { kind: 'pivot', id: pivot.id, sheetId: pivot.anchor.subUnitId }
      : { kind: 'ownedPivotChart', id: chart.id, sheetId }
  }
  const range = ranges.length === 1 ? ranges[0] : undefined
  if (!range || ![range.startRow, range.endRow, range.startCol, range.endCol].every(Number.isSafeInteger)
    || range.startRow < 0 || range.startCol < 0 || range.endRow < range.startRow || range.endCol < range.startCol
    || range.endRow >= (sheet.rowCount ?? 1_048_576) || range.endCol >= (sheet.columnCount ?? 16_384)
    || !canViewProtectedRanges(sheet, [range], userId)) return undefined
  const pivot = model.pivotTables?.find(candidate => candidate.anchor.subUnitId === sheetId
    && containsPoint(candidate.outputRange ?? { startRow: candidate.anchor.row, endRow: candidate.anchor.row,
      startCol: candidate.anchor.col, endCol: candidate.anchor.col }, range.startRow, range.startCol))
  if (pivot) return canReadPivot(model, pivot, userId) ? { kind: 'pivot', id: pivot.id, sheetId } : undefined
  const table = model.tables?.find(candidate => candidate.sheetId === sheetId
    && containsPoint(candidate.range, range.startRow, range.startCol) && containsPoint(candidate.range, range.endRow, range.endCol))
  return table ? { kind: 'table', id: table.id, sheetId } : undefined
}

export function sameSheetSlicerInsertSource(first: SheetSlicerInsertSource | undefined,
  second: SheetSlicerInsertSource | undefined): boolean {
  return first?.kind === second?.kind && first?.id === second?.id && first?.sheetId === second?.sheetId
}


/** The dialog may be hosted on a different sheet from the resolved drawing destination. */
export function canInsertSlicerDrawing(model: WorkbookModel, sheetId: string, userId: string): boolean {
  const sheet = model.sheets.find(candidate => candidate.id === sheetId)
  return !!sheet && canViewWorksheetProtection(sheet, userId) && canEditWorksheetProtection(sheet, userId)
    && !nativeSheetRestriction(sheet.nativeProtection ?? undefined, 'objects')
}

export function resolveExplicitSlicerSource(model: WorkbookModel, target: SheetSlicerInsertTarget, userId: string): SheetSlicerInsertSource | undefined {
  const sheetId = target.subUnitId, sheet = model.sheets.find(item => item.id === sheetId)
  if (target.unitId !== model.id || !sheet || !canViewWorksheetProtection(sheet, userId)) return
  switch (target.kind) {
    case 'table': {
      const table = model.tables?.find(item => item.sheetId === sheetId && item.id === target.tableId)
      if (table && canViewProtectedRanges(sheet, [table.range], userId)) return { kind: 'table', id: table.id, sheetId }
      return
    }
    case 'pivotTable': {
      const pivot = model.pivotTables?.find(item => item.id === target.pivotTableId && item.anchor.subUnitId === sheetId)
      if (pivot && canReadPivot(model, pivot, userId)) return { kind: 'pivot', id: pivot.id, sheetId }
      return
    }
    case 'pivotChart': return resolveSheetSlicerInsertSource(model, sheetId, [], [{ kind: 'chart', id: target.pivotChartId }], userId)
  }
}

export function slicerResolvedTarget(unitId: string, source: SheetSlicerInsertSource): SheetSlicerResolvedTarget {
  const subUnitId = source.sheetId
  switch (source.kind) {
    case 'table': return { kind: 'table', unitId, subUnitId, tableId: source.id }
    case 'pivot': return { kind: 'pivotTable', unitId, subUnitId, pivotTableId: source.id }
    case 'ownedPivotChart': return { kind: 'ownedPivotChart', unitId, subUnitId, pivotChartId: source.id }
  }
}

/** Convert the scrollable pane to unscaled sheet coordinates at confirmation time. */
export function slicerDialogPlacement(control: 'slicer' | 'timeline', viewport?: GridViewport,
  geometry?: Pick<SpreadsheetGeometry, 'headerWidth' | 'headerHeight' | 'frozenWidth' | 'frozenHeight' | 'sheetOriginX' | 'sheetOriginY'>) {
  const size = control === 'timeline' ? { width: 420, height: 140 } : { width: 220, height: 280 }
  const fallback = { size, position: { x: 200, y: 200 } }
  if (!viewport || !geometry || !Number.isFinite(viewport.zoom) || viewport.zoom <= 0) return fallback
  const { zoom, scrollLeft, scrollTop } = viewport
  const left = geometry.sheetOriginX + geometry.frozenWidth + scrollLeft / zoom
  const top = geometry.sheetOriginY + geometry.frozenHeight + scrollTop / zoom
  const width = (viewport.width - geometry.headerWidth) / zoom - geometry.frozenWidth
  const height = (viewport.height - geometry.headerHeight) / zoom - geometry.frozenHeight
  if (![left, top, width, height].every(Number.isFinite) || width <= 0 || height <= 0) return fallback
  return { size, position: { x: Math.max(0, Math.round(left + (width - size.width) / 2)),
    y: Math.max(0, Math.round(top + (height - size.height) / 2)) } }
}
