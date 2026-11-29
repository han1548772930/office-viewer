import type { ShapeRenderInput, SheetShapeGuideValue } from '../../domain/sheet-shapes.ts'
import { SHEET_SHAPE_PRESET_GEOMETRY, sheetShapeGeometry } from './sheet-shape-geometry.ts'
import { assertSheetShapeJson, SheetShapeError } from './sheet-shape-model.ts'

export interface ShapePublicAdjustmentHandle {
  type: 'ahXY' | 'ahPolar'; pos: { x: SheetShapeGuideValue; y: SheetShapeGuideValue }
  gdRefX?: string; gdRefY?: string; gdRefR?: string; gdRefAng?: string
  minX?: SheetShapeGuideValue; maxX?: SheetShapeGuideValue; minY?: SheetShapeGuideValue; maxY?: SheetShapeGuideValue
  minR?: SheetShapeGuideValue; maxR?: SheetShapeGuideValue; minAng?: SheetShapeGuideValue; maxAng?: SheetShapeGuideValue
  resolvedMinX?: number; resolvedMaxX?: number; resolvedMinY?: number; resolvedMaxY?: number
  resolvedMinR?: number; resolvedMaxR?: number; resolvedMinAng?: number; resolvedMaxAng?: number
  resolvedPos: { x: number; y: number }; resolvedCenter?: { x: number; y: number }; currentAdjustValues: Record<string, number>
}
export function shapeAdjustmentHandles(shape: ShapeRenderInput): ShapePublicAdjustmentHandle[] {
  const geometry = sheetShapeGeometry(shape)
  return geometry?.handles.map(handle => {
    const result: ShapePublicAdjustmentHandle = { type: handle.kind === 'xy' ? 'ahXY' : 'ahPolar', pos: { x: handle.x, y: handle.y }, resolvedPos: { ...handle.position },
      currentAdjustValues: Object.fromEntries([handle.xGuide, handle.yGuide, handle.radiusGuide, handle.angleGuide].filter((name): name is string => name !== undefined).map(name => [name, geometry.guides[name]!])) }
    for (const [source, target] of [['xGuide', 'gdRefX'], ['yGuide', 'gdRefY'], ['radiusGuide', 'gdRefR'], ['angleGuide', 'gdRefAng'], ['minX', 'minX'], ['maxX', 'maxX'], ['minY', 'minY'], ['maxY', 'maxY'], ['minRadius', 'minR'], ['maxRadius', 'maxR'], ['minAngle', 'minAng'], ['maxAngle', 'maxAng']] as const) if (handle[source] !== undefined) Object.assign(result, { [target]: handle[source] })
    for (const [source, target] of [['minX', 'resolvedMinX'], ['maxX', 'resolvedMaxX'], ['minY', 'resolvedMinY'], ['maxY', 'resolvedMaxY'], ['minRadius', 'resolvedMinR'], ['maxRadius', 'resolvedMaxR'], ['minAngle', 'resolvedMinAng'], ['maxAngle', 'resolvedMaxAng']] as const) if (handle.limits[source] !== undefined) result[target] = handle.limits[source]
    if (handle.kind === 'polar') result.resolvedCenter = { x: geometry.guides.hc!, y: geometry.guides.vc! }
    return result
  }) ?? []
}
/** Apply only declared adjustment names and commit their bounded author
 * values. Clamps are recalculated because limits may depend on other guides. */
export function shapeWithAdjustmentValues<T extends ShapeRenderInput>(shape: T, patch: Record<string, number>): T {
  assertSheetShapeJson(patch)
  if (shape.source.kind === 'path') throw new SheetShapeError('SHEET_SHAPE_ADJUSTMENT', 'SVG自由路径没有调整参数。')
  const source = shape.source, definition = source.kind === 'custom' ? source.geometry : SHEET_SHAPE_PRESET_GEOMETRY[source.preset]
  if (!definition) throw new SheetShapeError('SHEET_SHAPE_ADJUSTMENT', '形状没有可调整的几何。')
  const allowed = new Set(definition.adjustments.map(guide => guide.name)), adjustments = { ...source.adjustments, ...patch }
  for (const [name, value] of Object.entries(patch)) if (!allowed.has(name) || typeof value !== 'number') throw new SheetShapeError('SHEET_SHAPE_ADJUSTMENT', '未知形状调整参数或数值无效。')
  let next = { ...shape, source: { ...source, adjustments } }
  for (let pass = 0; pass < 8; pass++) {
    let changed = false
    for (const handle of sheetShapeGeometry(next)?.handles ?? []) for (const [name, min, max] of [[handle.xGuide, handle.limits.minX, handle.limits.maxX], [handle.yGuide, handle.limits.minY, handle.limits.maxY], [handle.radiusGuide, handle.limits.minRadius, handle.limits.maxRadius], [handle.angleGuide, handle.limits.minAngle, handle.limits.maxAngle]] as const) {
      if (!name || !Object.hasOwn(patch, name)) continue
      const before = adjustments[name]!, value = Math.max(min ?? -Infinity, Math.min(max ?? Infinity, before))
      if (value !== before) { adjustments[name] = value; changed = true }
    }
    if (!changed) return next
    next = { ...next, source: { ...source, adjustments: { ...adjustments } } }
  }
  throw new SheetShapeError('SHEET_SHAPE_ADJUSTMENT', '相互依赖的调整参数没有收敛。')
}
