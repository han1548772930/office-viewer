import type { SheetDrawingAffineGeometry } from '../../domain/sheet-drawings.ts'
import type { ShapeRenderInput, SheetShapeConnector, SheetShapeEndpoint } from '../../domain/sheet-shapes.ts'
import { drawingAffinePoint, invertDrawingAffine } from '../../domain/drawing-affine.ts'
import { sheetShapeGeometry, type SheetShapeResolvedGeometry, type SheetShapeResolvedCommand } from './sheet-shape-geometry.ts'
import { SheetShapeError } from './sheet-shape-model.ts'

export interface SheetShapeConnectorContext {
  shapes: readonly ShapeRenderInput[]
  geometry?(shape: ShapeRenderInput): SheetDrawingAffineGeometry
}
interface Endpoint { x: number; y: number; angle?: number }
function frame(shape: ShapeRenderInput, context: SheetShapeConnectorContext): SheetDrawingAffineGeometry { return context.geometry?.(shape) ?? shape.geometry }
export function resolveSheetShapeConnection(shape: ShapeRenderInput, index: number, context: SheetShapeConnectorContext): Endpoint {
  const geometry = sheetShapeGeometry(shape), site = geometry?.connections[index]
  if (!Number.isSafeInteger(index) || index < 0 || !site) throw new SheetShapeError('SHEET_SHAPE_CONNECTION', '目标形状连接点不存在。')
  const matrix = frame(shape, context).matrix, angle = site.angle * Math.PI / 180, dx = matrix.a * Math.cos(angle) + matrix.c * Math.sin(angle), dy = matrix.b * Math.cos(angle) + matrix.d * Math.sin(angle)
  return { ...drawingAffinePoint(matrix, site.x, site.y), angle: Math.atan2(dy, dx) }
}
function endpoint(shape: ShapeRenderInput, value: SheetShapeEndpoint, context: SheetShapeConnectorContext): Endpoint {
  if (value.shapeId !== undefined) {
    const target = context.shapes.find(candidate => candidate.id === value.shapeId)
    if (!target || target.id === shape.id) throw new SheetShapeError('SHEET_SHAPE_CONNECTION', '连接线不能绑定缺失的目标或自身。')
    return resolveSheetShapeConnection(target, value.connectionIndex!, context)
  }
  return drawingAffinePoint(frame(shape, context).matrix, value.x, value.y)
}
function distinct(points: Endpoint[]): Endpoint[] { return points.filter((point, index) => index === 0 || Math.hypot(point.x - points[index - 1]!.x, point.y - points[index - 1]!.y) > 1e-8) }
/** Author-specified bend points remain local. Automatic routes follow target
 * connection normals, including rotated, sheared and reflected target frames. */
export function resolveSheetShapeConnectorRoute(shape: ShapeRenderInput, connector: SheetShapeConnector, context: SheetShapeConnectorContext): Array<{ x: number; y: number }> {
  const start = endpoint(shape, connector.start, context), end = endpoint(shape, connector.end, context), inverse = invertDrawingAffine(frame(shape, context).matrix)
  if (connector.route?.length) return distinct([start, ...connector.route.map(point => drawingAffinePoint(frame(shape, context).matrix, point.x, point.y)), end]).map(point => drawingAffinePoint(inverse, point.x, point.y))
  if (connector.routing === 'straight') return [start, end].map(point => drawingAffinePoint(inverse, point.x, point.y))
  const direction = (point: Endpoint, other: Endpoint, reverse = false) => {
    if (point.angle !== undefined) return Math.abs(Math.cos(point.angle)) >= Math.abs(Math.sin(point.angle)) ? { x: Math.sign(Math.cos(point.angle)), y: 0 } : { x: 0, y: Math.sign(Math.sin(point.angle)) }
    const dx = other.x - point.x, dy = other.y - point.y, sign = reverse ? -1 : 1
    return Math.abs(dx) >= Math.abs(dy) ? { x: Math.sign(dx || sign), y: 0 } : { x: 0, y: Math.sign(dy || sign) }
  }, a = direction(start, end), b = direction(end, start, true), stub = Math.max(8, Math.min(32, Math.hypot(end.x - start.x, end.y - start.y) / 4)),
    first = { x: start.x + a.x * stub, y: start.y + a.y * stub }, last = { x: end.x + b.x * stub, y: end.y + b.y * stub }, points: Endpoint[] = [start, first]
  if (a.x && b.x) { const middle = (first.x + last.x) / 2; points.push({ x: middle, y: first.y }, { x: middle, y: last.y }) }
  else if (a.y && b.y) { const middle = (first.y + last.y) / 2; points.push({ x: first.x, y: middle }, { x: last.x, y: middle }) }
  else points.push(a.x ? { x: last.x, y: first.y } : { x: first.x, y: last.y })
  points.push(last, end)
  return distinct(points).map(point => drawingAffinePoint(inverse, point.x, point.y))
}
export function sheetShapeConnectorGeometry(shape: ShapeRenderInput, context: SheetShapeConnectorContext): SheetShapeResolvedGeometry | undefined {
  const connector = shape.shapeData?.connector
  if (!connector) return sheetShapeGeometry(shape)
  const points = resolveSheetShapeConnectorRoute(shape, connector, context), commands: SheetShapeResolvedCommand[] = []
  if (points.length) commands.push({ kind: 'move', ...points[0]! })
  if (connector.routing === 'curved' && points.length > 2) {
    for (let index = 1; index < points.length - 1; index++) { const point = points[index]!, next = points[index + 1]!; commands.push({ kind: 'quadratic', x1: point.x, y1: point.y, x: (point.x + next.x) / 2, y: (point.y + next.y) / 2 }) }
    commands.push({ kind: 'line', ...points[points.length - 1]! })
  } else for (const point of points.slice(1)) commands.push({ kind: 'line', ...point })
  return { paths: [{ fill: 'none', stroke: true, extrusion: false, commands }], textRect: { left: 0, top: 0, width: shape.geometry.width, height: shape.geometry.height }, connections: [], handles: [], guides: {} }
}
/** Detach before deleting a referenced owner, preserving the last visible
 * endpoint in the surviving connector's own coordinate space. */
export function detachSheetShapeConnections<T extends ShapeRenderInput>(shapes: readonly T[], removed: ReadonlySet<string>, context: SheetShapeConnectorContext): T[] {
  return shapes.filter(shape => !removed.has(shape.id)).map(shape => {
    const connector = shape.shapeData?.connector
    if (!connector || ![connector.start, connector.end].some(endpoint => endpoint.shapeId !== undefined && removed.has(endpoint.shapeId))) return shape
    const inverse = invertDrawingAffine(frame(shape, context).matrix), detach = (value: SheetShapeEndpoint): SheetShapeEndpoint => {
      if (value.shapeId === undefined || !removed.has(value.shapeId)) return value
      const world = endpoint(shape, value, context)
      return drawingAffinePoint(inverse, world.x, world.y)
    }
    return { ...shape, shapeData: { ...shape.shapeData!, connector: { ...connector, start: detach(connector.start), end: detach(connector.end) } } }
  })
}
