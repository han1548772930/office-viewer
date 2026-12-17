import type { SheetDrawingAffineGeometry, SheetDrawingShapeDTO } from '../../domain/sheet-drawings.ts'
import { SheetShapePlacementKinds, type SheetShapeMarker, type SheetShapePlacement } from '../../domain/sheet-shapes.ts'
import { drawingAffineFrame, drawingAffineWithFrame, multiplyDrawingAffine, normalizeDrawingAffineGeometry, type DrawingAffineBounds } from '../../domain/drawing-affine.ts'
import type { SheetImageAxes } from '../sheet-images/sheet-image-placement.ts'
import { sheetImageAnchorAt, sheetImageProjectAnchor, sheetImagePublicMarker } from '../sheet-images/sheet-image-placement.ts'
import { normalizeSheetShape, SheetShapeError } from './sheet-shape-model.ts'

const project = (axes: SheetImageAxes, marker: SheetShapeMarker) => sheetImageProjectAnchor(axes, { row: marker.row, column: marker.column, offsetX: marker.columnOffset, offsetY: marker.rowOffset })
export function sheetShapeFrame(shape: SheetDrawingShapeDTO, axes: SheetImageAxes): DrawingAffineBounds {
  const placement = shape.placement
  if (!placement) return drawingAffineFrame(shape.geometry)
  if (placement.kind === SheetShapePlacementKinds.None) return { left: placement.left, top: placement.top, width: placement.width, height: placement.height }
  const origin = project(axes, placement.from)
  if (placement.kind === SheetShapePlacementKinds.Position) return { ...origin, width: placement.width, height: placement.height }
  const end = project(axes, placement.to)
  return { ...origin, width: Math.max(0, end.left - origin.left), height: Math.max(0, end.top - origin.top) }
}
/** A collapsed two-cell anchor retains its author transform for undo/unhide;
 * the host omits its drawing until both projected extents become positive. */
export function sheetShapeDrawingGeometry(shape: SheetDrawingShapeDTO, axes: SheetImageAxes): SheetDrawingAffineGeometry {
  const frame = sheetShapeFrame(shape, axes)
  if (frame.width <= 0 || frame.height <= 0) return normalizeDrawingAffineGeometry(shape.geometry)
  const projected = drawingAffineWithFrame(shape.geometry, frame)
  // Keep the author coordinate space stable. Connector fallback points and
  // custom numeric paths therefore scale with two-cell placements as a whole.
  return normalizeDrawingAffineGeometry({ width: shape.geometry.width, height: shape.geometry.height,
    matrix: multiplyDrawingAffine(projected.matrix, { a: projected.width / shape.geometry.width, b: 0, c: 0, d: projected.height / shape.geometry.height, e: 0, f: 0 }) })
}
export function sheetShapePlacementFromGeometry(geometry: SheetDrawingAffineGeometry, kind: SheetShapePlacement['kind'], axes: SheetImageAxes): SheetShapePlacement {
  const frame = drawingAffineFrame(geometry)
  if (kind === SheetShapePlacementKinds.None) return { kind, ...frame }
  if (frame.left < 0 || frame.top < 0) throw new SheetShapeError('SHEET_SHAPE_PLACEMENT', '随单元格移动的形状必须位于工作表内。')
  const from = sheetImagePublicMarker(sheetImageAnchorAt(axes, frame.left, frame.top))
  return kind === SheetShapePlacementKinds.Position ? { kind, from, width: frame.width, height: frame.height }
    : { kind, from, to: sheetImagePublicMarker(sheetImageAnchorAt(axes, frame.left + frame.width, frame.top + frame.height)) }
}
export function sheetShapeWithDrawingGeometry(shape: SheetDrawingShapeDTO, geometry: SheetDrawingAffineGeometry, axes: SheetImageAxes): SheetDrawingShapeDTO {
  const valid = normalizeDrawingAffineGeometry(geometry)
  return normalizeSheetShape({ ...shape, geometry: valid, ...(shape.placement ? { placement: sheetShapePlacementFromGeometry(valid, shape.placement.kind, axes) } : {}) }, shape.sheetId)
}
export function sheetShapeWithPlacement(shape: SheetDrawingShapeDTO, placement: SheetShapePlacement, axes: SheetImageAxes): SheetDrawingShapeDTO {
  const candidate = normalizeSheetShape({ ...shape, placement }, shape.sheetId), frame = sheetShapeFrame(candidate, axes)
  if (frame.width <= 0 || frame.height <= 0) throw new SheetShapeError('SHEET_SHAPE_PLACEMENT', '形状结束锚点必须位于起始锚点之后。')
  candidate.geometry = drawingAffineWithFrame(candidate.geometry, frame)
  return candidate
}
