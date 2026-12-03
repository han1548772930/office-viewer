import type { WorkbookModel } from '../../domain/model.ts'
import { toExcelWorkbookView } from '../../services/excelViewAdapter.ts'
import { createSheetSelectionAxisIndexes } from '../sheet-workbench/sheet-selection.ts'
import { SheetDrawingError } from '../drawing-groups/drawing-group-types.ts'
import type { SheetDrawingMoveRequest } from '../drawing-groups/drawing-group-move.ts'
import { primaryChartForSheet, readChartSheet } from '../charts/chart-sheet-model.ts'
import { chartDrawingWorldBounds } from '../charts/chart-drawing-affine.ts'
import { GRID_HEADER_HEIGHT, GRID_HEADER_WIDTH } from '../../rendering/spreadsheet/layout.ts'

/** Reuse the Canvas view's extent and visible axes, including table filters and auto-height. */
export function sheetDrawingMoveExtent(workbook: WorkbookModel, sheetId: string): SheetDrawingMoveRequest['extent'] {
  const sheet = workbook.sheets.find(sheet => sheet.id === sheetId)
  if (!sheet) throw new SheetDrawingError('not-found', '绘图所在工作表已移除。')
  if (readChartSheet(sheet)) {
    const primary = primaryChartForSheet(workbook, sheetId)
    if (!primary) throw new SheetDrawingError('not-found', '图表工作表的主图已移除。')
    const page = chartDrawingWorldBounds(primary)
    if (![page.left, page.top, page.width, page.height].every(Number.isFinite) || page.width <= 0 || page.height <= 0) {
      throw new SheetDrawingError('invalid-geometry', '图表工作表的页面边界无效。')
    }
    return { left: page.left - GRID_HEADER_WIDTH, top: page.top - GRID_HEADER_HEIGHT,
      width: page.width, height: page.height, constrainAll: true }
  }
  const view = toExcelWorkbookView(workbook).sheets.find(sheet => sheet.id === sheetId)
  if (!view) throw new SheetDrawingError('not-found', '绘图所在工作表已移除。')
  const axes = createSheetSelectionAxisIndexes(view)
  return { width: axes.columns.offset(axes.columns.count), height: axes.rows.offset(axes.rows.count) }
}
