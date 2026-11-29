import type { ShapeRenderInput, SheetShapeConnector, SheetShapeEndpoint } from '../../domain/sheet-shapes.ts'
import { drawingAffineBounds, drawingAffinePoint, invertDrawingAffine, multiplyDrawingAffine } from '../../domain/drawing-affine.ts'
import { sheetShapeGeometry } from './sheet-shape-geometry.ts'
import { resolveSheetShapeConnection, resolveSheetShapeConnectorRoute, type SheetShapeConnectorContext } from './sheet-shape-connectors.ts'
import { shapeWithAdjustmentValues } from './shape-adjustments.ts'
import { assertSheetShapeJson, SheetShapeError } from './sheet-shape-model.ts'
import { sheetSmartArtPresentationShapes } from './sheet-smart-art-presentation.ts'

export type ShapeEditHandle = { kind: 'adjust'; index: number } | { kind: 'endpoint'; end: 'start' | 'end' } | { kind: 'route'; index: number }
export interface ShapeEditControl { handle: ShapeEditHandle; local: { x: number; y: number }; world: { x: number; y: number }; label: string; bound?: boolean }
export const shapeEditHandleId = (handle: ShapeEditHandle): string => handle.kind === 'endpoint' ? `endpoint:${handle.end}` : `${handle.kind}:${handle.index}`
export function shapeEditControls(shape: ShapeRenderInput, context: SheetShapeConnectorContext): ShapeEditControl[] {
  const connector = shape.shapeData?.connector, result: ShapeEditControl[] = []
  if (connector) {
    const points = resolveSheetShapeConnectorRoute(shape, connector, context)
    for (const end of ['start', 'end'] as const) {
      const local = end === 'start' ? points[0]! : points.at(-1)!
      result.push({ handle: { kind: 'endpoint', end }, local, world: drawingAffinePoint(shape.geometry.matrix, local.x, local.y), label: end === 'start' ? '连接线起点' : '连接线终点', bound: connector[end].shapeId !== undefined })
    }
    for (const [index, local] of (connector.route ?? []).entries()) result.push({ handle: { kind: 'route', index }, local: { ...local }, world: drawingAffinePoint(shape.geometry.matrix, local.x, local.y), label: `连接线路径点 ${index + 1}` })
  } else for (const [index, handle] of (sheetShapeGeometry(shape)?.handles ?? []).entries()) result.push({ handle: { kind: 'adjust', index }, local: { ...handle.position }, world: drawingAffinePoint(shape.geometry.matrix, handle.position.x, handle.position.y), label: `形状调整点 ${index + 1}` })
  return result
}
export interface ShapeConnectionSite { shapeId: string; index: number; point: { x: number; y: number } }
export interface ShapeConnectionSiteSearch { sites: ShapeConnectionSite[]; unresolved: Array<{ shapeId: string; code: string; message: string }> }
export function searchShapeConnectionSites(shapes: readonly ShapeRenderInput[], exclude: string, eligible: (shape: ShapeRenderInput) => boolean = () => true): ShapeConnectionSiteSearch {
  const context = { shapes }, result: ShapeConnectionSiteSearch = { sites: [], unresolved: [] }
  for (const shape of shapes) {
    // Permission callbacks stay outside the geometry catch and cannot be hidden
    // by an unrelated unsupported native shape.
    if (shape.id === exclude || shape.visible === false || shape.selectable === false || !eligible(shape)) continue
    try { const sites = (sheetShapeGeometry(shape)?.connections ?? []).map((_site, index) => ({ shapeId: shape.id, index, point: resolveSheetShapeConnection(shape, index, context) })); result.sites.push(...sites) }
    catch (reason) { if (!(reason instanceof SheetShapeError)) throw reason; result.unresolved.push({ shapeId: shape.id, code: reason.code, message: reason.message }) }
  }
  return result
}
export function shapeConnectionSites(shapes: readonly ShapeRenderInput[], exclude: string, eligible: (shape: ShapeRenderInput) => boolean = () => true): ShapeConnectionSite[] { return searchShapeConnectionSites(shapes, exclude, eligible).sites }
/** Bounded numerical inverse of the one DrawingML guide evaluator. A control
 * may drive up to two guides; limits are reevaluated after every candidate. */
export function shapeAdjustmentAtPoint<T extends ShapeRenderInput>(shape: T, index: number, point: { x: number; y: number }): T {
  assertSheetShapeJson(point)
  if (typeof point.x !== 'number' || typeof point.y !== 'number') throw new SheetShapeError('SHEET_SHAPE_ADJUSTMENT', '调整点坐标无效。')
  const initial = sheetShapeGeometry(shape), handle = initial?.handles[index]
  if (!Number.isSafeInteger(index) || index < 0 || !initial || !handle || shape.source.kind === 'path') throw new SheetShapeError('SHEET_SHAPE_ADJUSTMENT', '形状调整点不存在。')
  const refs = [...new Set([handle.xGuide, handle.yGuide, handle.radiusGuide, handle.angleGuide].filter((name): name is string => name !== undefined))]
  if (!refs.length || refs.length > 2) throw new SheetShapeError('SHEET_SHAPE_ADJUSTMENT', '调整点必须控制一到两个实际guide。')
  if (Math.hypot(handle.position.x - point.x, handle.position.y - point.y) < .01) return shape
  const score = (position: { x: number; y: number }) => Math.hypot(position.x - point.x, position.y - point.y), evaluate = (values: Record<string, number>) => {
    const candidate = shapeWithAdjustmentValues(shape, values), geometry = sheetShapeGeometry(candidate)!, position = geometry.handles[index]!.position
    return { shape: candidate, values: Object.fromEntries(refs.map(name => [name, geometry.guides[name]!])), position, error: score(position) }
  }
  let best = evaluate(Object.fromEntries(refs.map(name => [name, initial.guides[name]!]))), iterations = 0
  const interval = (name: string): [number, number] => {
    const entries = [[handle.xGuide, handle.limits.minX, handle.limits.maxX], [handle.yGuide, handle.limits.minY, handle.limits.maxY], [handle.radiusGuide, handle.limits.minRadius, handle.limits.maxRadius], [handle.angleGuide, handle.limits.minAngle, handle.limits.maxAngle]] as const,
      match = entries.find(([ref]) => ref === name), magnitude = Math.max(100000, Math.abs(initial.guides[name]!))
    return [match?.[1] ?? -magnitude * 10, match?.[2] ?? magnitude * 10]
  }
  // Coarse one-variable seeds escape zero derivatives at pinned endpoints and
  // cover angular wrap without assuming a particular preset's guide program.
  for (const name of refs) {
    const [min, max] = interval(name)
    for (let sample = 0; sample <= 8; sample++) { const candidate = evaluate({ ...best.values, [name]: min + (max - min) * sample / 8 }); if (candidate.error < best.error) best = candidate }
  }
  for (; iterations < 16 && best.error > .01; iterations++) {
    const jacobian = refs.map(name => {
      const [min, max] = interval(name), step = Math.max(.001, Math.min(Math.max(1, max - min), Math.max(1, Math.abs(best.values[name]!))) * 1e-4),
        positive = evaluate({ ...best.values, [name]: best.values[name]! + step }), negative = evaluate({ ...best.values, [name]: best.values[name]! - step }), delta = positive.values[name]! - negative.values[name]!
      return Math.abs(delta) < 1e-12 ? { x: 0, y: 0 } : { x: (positive.position.x - negative.position.x) / delta, y: (positive.position.y - negative.position.y) / delta }
    }), dx = point.x - best.position.x, dy = point.y - best.position.y, a = jacobian[0]!, b = jacobian[1], regularization = 1e-18,
      aa = a.x * a.x + a.y * a.y + regularization, av = a.x * dx + a.y * dy
    let delta: number[]
    if (b) { const ab = a.x * b.x + a.y * b.y, bb = b.x * b.x + b.y * b.y + regularization, bv = b.x * dx + b.y * dy, determinant = aa * bb - ab * ab
      delta = Math.abs(determinant) < 1e-28 ? [av / aa, bv / bb] : [(av * bb - bv * ab) / determinant, (bv * aa - av * ab) / determinant]
    } else delta = [av / aa]
    let improved = false
    for (const damping of [1, .5, .25, .125]) {
      const candidate = evaluate(Object.fromEntries(refs.map((name, index) => [name, best.values[name]! + delta[index]! * damping])))
      if (candidate.error + 1e-9 < best.error) { best = candidate; improved = true; break }
    }
    if (!improved) break
  }
  return best.shape
}
export interface ShapeHandleEditOptions { snapDistance?: number; skipBinding?: boolean; eligibleTarget?(shape: ShapeRenderInput): boolean }
/** All pointer and keyboard changes return a detached preview. A host commits
 * its source/data patch once after checking versions, owner and permissions. */
export function shapeAtEditHandle<T extends ShapeRenderInput>(shape: T, handle: ShapeEditHandle, world: { x: number; y: number }, context: SheetShapeConnectorContext, options: ShapeHandleEditOptions = {}): T {
  assertSheetShapeJson(world); assertSheetShapeJson(handle)
  if (typeof world.x !== 'number' || typeof world.y !== 'number') throw new SheetShapeError('SHEET_SHAPE_CONNECTOR', '连接点必须包含有限坐标。')
  if (!['adjust', 'endpoint', 'route'].includes(handle.kind) || handle.kind === 'endpoint' && !['start', 'end'].includes(handle.end)) throw new SheetShapeError('SHEET_SHAPE_CONNECTOR', '未知形状编辑控制点。')
  const original = shapeEditControls(shape, context).find(control => shapeEditHandleId(control.handle) === shapeEditHandleId(handle))
  if (original && Math.hypot(original.world.x - world.x, original.world.y - world.y) < 1e-8 && !(handle.kind === 'endpoint' && original.bound && options.skipBinding)) return shape
  const local = drawingAffinePoint(invertDrawingAffine(shape.geometry.matrix), world.x, world.y)
  if (handle.kind === 'adjust') return shapeAdjustmentAtPoint(shape, handle.index, local)
  const connector = shape.shapeData?.connector
  if (!connector) throw new SheetShapeError('SHEET_SHAPE_CONNECTOR', '目标形状没有连接线模型。')
  let next: SheetShapeConnector
  if (handle.kind === 'route') {
    if (!Number.isSafeInteger(handle.index) || handle.index < 0 || !connector.route?.[handle.index]) throw new SheetShapeError('SHEET_SHAPE_CONNECTOR', '连接线路径点不存在。')
    next = { ...connector, route: connector.route.map((point, index) => index === handle.index ? local : { ...point }) }
  } else {
    let endpoint: SheetShapeEndpoint = local
    if (!options.skipBinding) {
      const nearest = shapeConnectionSites(context.shapes, shape.id, options.eligibleTarget).map(site => ({ site, distance: Math.hypot(site.point.x - world.x, site.point.y - world.y) })).filter(value => value.distance <= (options.snapDistance ?? 8)).sort((a, b) => a.distance - b.distance)[0]
      if (nearest) endpoint = { ...local, shapeId: nearest.site.shapeId, connectionIndex: nearest.site.index }
    }
    next = { ...connector, [handle.end]: endpoint }
  }
  return { ...shape, shapeData: { ...shape.shapeData!, connector: next } }
}
export function shapeEditWorldBounds(shape: ShapeRenderInput, context: SheetShapeConnectorContext) {
  const frame = drawingAffineBounds(shape.geometry), connector = shape.shapeData?.connector,
    points = connector ? resolveSheetShapeConnectorRoute(shape, connector, context).map(point => drawingAffinePoint(shape.geometry.matrix, point.x, point.y)) : []
  let left = frame.left, top = frame.top, right = frame.left + frame.width, bottom = frame.top + frame.height
  for (const point of points) { left = Math.min(left, point.x); top = Math.min(top, point.y); right = Math.max(right, point.x); bottom = Math.max(bottom, point.y) }
  const frames = shape.shapeData?.smartArt ? sheetSmartArtPresentationShapes(shape) : [], text = shape.shapeData?.text?.geometry
  if (text) { const bounds = drawingAffineBounds({ ...text, matrix: multiplyDrawingAffine(shape.geometry.matrix, text.matrix) }); left = Math.min(left, bounds.left); top = Math.min(top, bounds.top); right = Math.max(right, bounds.left + bounds.width); bottom = Math.max(bottom, bounds.top + bounds.height) }
  for (const child of frames) { const bounds = shapeEditWorldBounds(child, { shapes: frames }); left = Math.min(left, bounds.left); top = Math.min(top, bounds.top); right = Math.max(right, bounds.left + bounds.width); bottom = Math.max(bottom, bounds.top + bounds.height) }
  return { left, top, width: Math.max(.01, right - left), height: Math.max(.01, bottom - top) }
}
