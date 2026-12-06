import { drawingAffinePoint } from '../../../domain/drawing-affine'
import { sheetShapePathStroke } from '../../../domain/sheet-shapes'
import type { DocumentShapeCommand } from '../commands/document-shape-commands'
import type { LayoutPage } from '../layout/document-layout-types'
import type { DocumentLayoutShape } from '../layout/document-shape-layout'
import type { DocumentPoint } from '../model/document-model'
import { freehandStrokeGeometry, isFreehandGeometry, type FreehandPoint, type FreehandStyle } from '../../drawing-groups/freehand-stroke'

export function documentFreehandStrokeCommand(points: readonly FreehandPoint[], style: FreehandStyle,
  page: Pick<LayoutPage, 'x' | 'y'>, anchor: DocumentPoint): DocumentShapeCommand {
  const stroke = freehandStrokeGeometry(points, style)
  return { id: 'doc.command.insert-shape', name: style.tool === 'pen' ? '画笔' : '荧光笔',
    source: stroke.source, shapeData: stroke.shapeData, transform: { width: stroke.width, height: stroke.height },
    placement: { wrappingStyle: 'inFrontOfText', anchor: { paragraphId: anchor.cellBlockId ?? anchor.blockId,
      position: 'offset', offset: anchor.offset }, position: { horizontalOffset: stroke.left - page.x,
      verticalOffset: stroke.top - page.y, verticalRelativeFrom: 0 } } }
}

function pointDistance(point: FreehandPoint, start: FreehandPoint, end: FreehandPoint): number {
  const x = end.x - start.x, y = end.y - start.y, length = x * x + y * y
  const at = length ? Math.max(0, Math.min(1, ((point.x - start.x) * x + (point.y - start.y) * y) / length)) : 0
  return Math.hypot(point.x - start.x - x * at, point.y - start.y - y * at)
}

function segmentsTouch(a: FreehandPoint, b: FreehandPoint, c: FreehandPoint, d: FreehandPoint, radius: number): boolean {
  const side = (first: FreehandPoint, last: FreehandPoint, point: FreehandPoint) =>
    (last.x - first.x) * (point.y - first.y) - (last.y - first.y) * (point.x - first.x)
  if ((side(a, b, c) < 0) !== (side(a, b, d) < 0) && (side(c, d, a) < 0) !== (side(c, d, b) < 0)) return true
  return Math.min(pointDistance(a, c, d), pointDistance(b, c, d), pointDistance(c, a, b), pointDistance(d, a, b)) <= radius
}

/** Match the authored ink line, including transformed segments and whole-stroke
 * erasure when a sparse pointer event crosses the line between samples. */
export function documentFreehandTouches(item: DocumentLayoutShape, begin: FreehandPoint, end: FreehandPoint, tolerance: number): boolean {
  const source = item.shape.source
  if (source.kind !== 'custom' || !isFreehandGeometry(source)) return false
  const { matrix, width, height } = item.geometry
  const scale = Math.max(Math.hypot(matrix.a, matrix.b), Math.hypot(matrix.c, matrix.d))
  const paint = item.shape.shapeData
  const maxWidth = paint?.stroke?.width ?? paint?.pathStrokes?.reduce((max, stroke) => Math.max(max, stroke.width), 1) ?? 1
  const maxRadius = tolerance + maxWidth * scale / 2
  if (Math.max(begin.x, end.x) + maxRadius < item.x || Math.min(begin.x, end.x) - maxRadius > item.x + item.width
    || Math.max(begin.y, end.y) + maxRadius < item.y || Math.min(begin.y, end.y) - maxRadius > item.y + item.height) return false
  for (const [index, path] of source.geometry.paths.entries()) {
    if (!path.stroke) continue
    const radius = tolerance + (sheetShapePathStroke(paint, index)?.width ?? 1) * scale / 2
    const scaleX = width / (path.width ?? width), scaleY = height / (path.height ?? height)
    let previous: FreehandPoint | undefined
    for (const command of path.commands) {
      if (command.kind !== 'move' && command.kind !== 'line') { previous = undefined; continue }
      const [x, y] = command.values
      const point = drawingAffinePoint(matrix, Number(x) * scaleX, Number(y) * scaleY)
      if (command.kind === 'line' && previous && segmentsTouch(begin, end, previous, point, radius)) return true
      previous = point
    }
  }
  return false
}
