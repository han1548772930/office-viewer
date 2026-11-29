import type { CellRange, WorkbookModel } from '../../domain/model.ts'
import type { ShapeRenderInput } from '../../domain/sheet-shapes.ts'
import { drawingAffineBounds, drawingAffinePoint } from '../../domain/drawing-affine.ts'
import { GRID_HEADER_HEIGHT, GRID_HEADER_WIDTH } from '../../rendering/spreadsheet/layout.ts'
import { sheetClipboardObjectAxes, sheetClipboardObjectRange } from '../sheet-workbench/sheet-clipboard-object-geometry.ts'
import { resolveSheetShapeConnectorRoute } from './sheet-shape-connectors.ts'
import { sheetShapeDrawingGeometry } from './sheet-shape-placement.ts'

/** Moving a target changes all incoming connectors' observable routes. Cycles
 * terminate by ID and never recursively mutate the saved author endpoints. */
export function sheetShapeDependentIds(shapes: readonly ShapeRenderInput[], changed: Iterable<string>): Set<string> {
  const ids = new Set(changed)
  let added = true
  while (added) {
    added = false
    for (const shape of shapes) if (!ids.has(shape.id) && [shape.shapeData?.connector?.start.shapeId, shape.shapeData?.connector?.end.shapeId].some(id => id !== undefined && ids.has(id))) { ids.add(shape.id); added = true }
  }
  return ids
}
export function sheetShapeReferencedIds(shapes: readonly ShapeRenderInput[], ids: ReadonlySet<string>): Set<string> {
  return new Set(shapes.filter(shape => ids.has(shape.id)).flatMap(shape => [shape.shapeData?.connector?.start.shapeId, shape.shapeData?.connector?.end.shapeId].filter((id): id is string => id !== undefined)))
}
/** Include the actual world route outside its saved frame. The same bounds
 * feed Before and candidate permission checks, including two-cell scaling. */
export function sheetShapeDependencyRanges(workbook: WorkbookModel, sheetId: string, ids: ReadonlySet<string>): CellRange[] {
  const sheet = workbook.sheets.find(sheet => sheet.id === sheetId)
  if (!sheet) return []
  const shapes = sheet.shapes ?? [], axes = sheetClipboardObjectAxes(workbook, sheet), byId = new Map(shapes.map(shape => [shape.id, shape])), ranges = new Map<string, CellRange>()
  for (const shape of shapes) if (ids.has(shape.id)) {
    const geometry = sheetShapeDrawingGeometry(shape, axes), frame = drawingAffineBounds(geometry), points = shape.shapeData?.connector
      ? resolveSheetShapeConnectorRoute(shape, shape.shapeData.connector, { shapes, geometry: owner => sheetShapeDrawingGeometry(byId.get(owner.id)!, axes) }).map(point => drawingAffinePoint(geometry.matrix, point.x, point.y)) : []
    let left = frame.left, top = frame.top, right = frame.left + frame.width, bottom = frame.top + frame.height
    for (const point of points) { left = Math.min(left, point.x); top = Math.min(top, point.y); right = Math.max(right, point.x); bottom = Math.max(bottom, point.y) }
    const range = sheetClipboardObjectRange(workbook, sheetId, { left: GRID_HEADER_WIDTH + left, top: GRID_HEADER_HEIGHT + top, width: Math.max(.01, right - left), height: Math.max(.01, bottom - top) })
    ranges.set([range.startRow, range.startCol, range.endRow, range.endCol].join(':'), range)
  }
  return [...ranges.values()]
}
