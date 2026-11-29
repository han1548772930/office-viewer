import type { SheetDrawingShapeDTO } from '../../domain/sheet-drawings.ts'
import type { ShapeRenderInput } from '../../domain/sheet-shapes.ts'
import { drawingAffineFromFrame, drawingAffinePoint, invertDrawingAffine, multiplyDrawingAffine } from '../../domain/drawing-affine.ts'
import { normalizeShapeRenderInput, SheetShapeError } from './sheet-shape-model.ts'
import { sheetShapeGeometry } from './sheet-shape-geometry.ts'

/** Native cached drawing, rendering and convert-to-shapes consume one resolved
 * presentation projection. This is separate from the editable DiagramML tree. */
export function sheetSmartArtPresentationShapes(parent: SheetDrawingShapeDTO, ids?: readonly string[]): SheetDrawingShapeDTO[]
export function sheetSmartArtPresentationShapes(parent: ShapeRenderInput, ids?: readonly string[]): ShapeRenderInput[]
export function sheetSmartArtPresentationShapes(parent: ShapeRenderInput, ids?: readonly string[]): ShapeRenderInput[] {
  const data = parent.shapeData?.smartArt
  if (!data) throw new SheetShapeError('SHEET_SHAPE_SMARTART', '目标形状不含SmartArt语义。')
  if (ids && (ids.length !== data.presentationOrder.length || new Set(ids).size !== ids.length)) throw new SheetShapeError('SHEET_SHAPE_SMARTART_ID', 'SmartArt呈现ID映射无效。')
  const map = new Map(data.presentationOrder.map((id, index) => [id, ids?.[index] ?? `${parent.id}/${id}`])),
    matrix = multiplyDrawingAffine(parent.geometry.matrix, { a: parent.geometry.width / data.viewport.width, b: 0, c: 0, d: parent.geometry.height / data.viewport.height, e: 0, f: 0 }),
    result = data.presentationOrder.map(id => {
      const child = data.presentationShapes[id]!, geometry = drawingAffineFromFrame(child.geometry, child.geometry.rotation ?? 0)
      if (child.geometry.flipX || child.geometry.flipY) geometry.matrix = multiplyDrawingAffine(geometry.matrix, { a: child.geometry.flipX ? -1 : 1, b: 0, c: 0, d: child.geometry.flipY ? -1 : 1, e: child.geometry.flipX ? geometry.width : 0, f: child.geometry.flipY ? geometry.height : 0 })
      geometry.matrix = multiplyDrawingAffine(matrix, geometry.matrix)
      const projected = normalizeShapeRenderInput({ id: map.get(id)!, source: { kind: 'preset', ...child.source }, geometry, shapeData: child.data,
        ...(child.name ? { name: child.name } : {}), metadata: { smartArtSource: { shapeId: parent.id, presentationId: id, dataNodeIds: child.dataNodeIds,
          ...(child.textGeometry ? { textGeometry: child.textGeometry } : {}), ...(child.textBodyPadding ? { textBodyPadding: child.textBodyPadding } : {}) } } })
      if ('sheetId' in parent && typeof parent.sheetId === 'string') Object.assign(projected, { sheetId: parent.sheetId })
      return projected
    })
  for (const [index, id] of data.presentationOrder.entries()) {
    const child = data.presentationShapes[id]!, shape = result[index]!
    if (child.role !== 'connector' || !child.sourceId && !child.targetId) continue
    const point = (targetId: string | undefined, otherId: string | undefined, previous: { x: number; y: number } | undefined) => {
      const targetIndex = targetId ? data.presentationOrder.indexOf(targetId) : -1, target = targetIndex >= 0 ? result[targetIndex] : undefined
      if (!target) return previous ?? { x: 0, y: 0 }
      const otherIndex = otherId ? data.presentationOrder.indexOf(otherId) : -1, other = otherIndex >= 0 ? result[otherIndex] : undefined,
        center = other ? drawingAffinePoint(other.geometry.matrix, other.geometry.width / 2, other.geometry.height / 2) : drawingAffinePoint(shape.geometry.matrix, previous?.x ?? shape.geometry.width / 2, previous?.y ?? shape.geometry.height / 2),
        sites = sheetShapeGeometry(target)?.connections ?? [], nearest = sites.map((site, index) => ({ index, world: drawingAffinePoint(target.geometry.matrix, site.x, site.y) })).sort((a, b) => Math.hypot(a.world.x - center.x, a.world.y - center.y) - Math.hypot(b.world.x - center.x, b.world.y - center.y))[0],
        world = nearest?.world ?? drawingAffinePoint(target.geometry.matrix, target.geometry.width / 2, target.geometry.height / 2), inverse = invertDrawingAffine(shape.geometry.matrix), local = drawingAffinePoint(inverse, world.x, world.y)
      return nearest ? { ...local, shapeId: target.id, connectionIndex: nearest.index } : local
    }, connector = shape.shapeData?.connector
    shape.shapeData = { ...shape.shapeData ?? { version: 1 }, connector: { ...connector, start: point(child.sourceId, child.targetId, connector?.start), end: point(child.targetId, child.sourceId, connector?.end),
      ...(connector?.route ? { route: connector.route } : {}), routing: connector?.routing ?? (child.source.preset.startsWith('curved') ? 'curved' : child.source.preset.startsWith('bent') ? 'orthogonal' : 'straight') } }
    shape.metadata = { ...shape.metadata, smartArtPresentationRelations: { ...(child.sourceId ? { sourceId: map.get(child.sourceId) } : {}), ...(child.targetId ? { targetId: map.get(child.targetId) } : {}) } }
  }
  return result
}
