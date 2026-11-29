import type { SheetDrawingAffineGeometry, SheetDrawingShapeDTO } from '../../domain/sheet-drawings.ts'
import type { SheetShapeData, SheetShapePlacement } from '../../domain/sheet-shapes.ts'
import { drawingAffineFromFrame } from '../../domain/drawing-affine.ts'
import type { SheetImageAxes } from '../sheet-images/sheet-image-placement.ts'
import { SHEET_SHAPE_PRESET_GEOMETRY, sheetShapeGeometry } from './sheet-shape-geometry.ts'
import { sheetShapeCatalogEntry, sheetShapeDefaultData } from './sheet-shape-catalog.ts'
import { assertSheetShapeJson, normalizeSheetShape, normalizeSheetShapeData, SheetShapeError } from './sheet-shape-model.ts'
import { sheetShapeDrawingGeometry, sheetShapeWithDrawingGeometry, sheetShapeWithPlacement } from './sheet-shape-placement.ts'
import { resolveSheetShapeConnection } from './sheet-shape-connectors.ts'
import { shapeAffineTransform, shapeWithAffineTransform } from './shape-affine-transform.ts'

export interface SheetShapeCreateInput {
  id?: string; preset?: string; catalogId?: string; source?: SheetDrawingShapeDTO['source']; shapeData?: SheetShapeData
  left?: number; top?: number; width?: number; height?: number; rotation?: number; flipX?: boolean; flipY?: boolean; visible?: boolean; selectable?: boolean; name?: string; description?: string; placement?: SheetShapePlacement
}
export interface SheetShapePatch {
  source?: SheetDrawingShapeDTO['source']; shapeData?: SheetShapeData; geometry?: SheetDrawingAffineGeometry; placement?: SheetShapePlacement
  name?: string; description?: string; visible?: boolean; selectable?: boolean
  metadata?: Record<string, unknown>
  clear?: Array<'name' | 'description' | 'placement' | 'shapeData'>
}
export function createSheetShape(sheetId: string, input: SheetShapeCreateInput, existing: readonly SheetDrawingShapeDTO[] = []): SheetDrawingShapeDTO {
  assertSheetShapeJson(input)
  const catalog = input.catalogId ? sheetShapeCatalogEntry(input.catalogId) : undefined
  if (input.catalogId && !catalog) throw new SheetShapeError('SHEET_SHAPE_CATALOG', '形状选择器项目不存在。')
  const preset = catalog?.preset ?? input.preset ?? 'rect'
  if (!input.source && preset !== 'none' && preset !== 'smartArt' && !Object.hasOwn(SHEET_SHAPE_PRESET_GEOMETRY, preset)) throw new SheetShapeError('SHEET_SHAPE_PRESET', '形状预设不存在。')
  const data = input.shapeData ?? sheetShapeDefaultData(catalog ?? { preset, group: /(?:^line|Connector)/.test(preset) ? 'line' : 'basicShape' }), width = input.width ?? 160, height = input.height ?? (/^(?:line|straightConnector)/.test(preset) ? 1 : 100), name = input.name ?? (() => {
    const label = catalog?.label ?? '形状', names = new Set(existing.map(shape => shape.name)); let index = 1
    while (names.has(`${label} ${index}`)) index++
    return `${label} ${index}`
  })()
  if (data.smartArt && preset !== 'smartArt') throw new SheetShapeError('SHEET_SHAPE_SMARTART', 'SmartArt数据需要SmartArt宿主。')
  const shape = normalizeSheetShape({ id: input.id ?? crypto.randomUUID(), sheetId, name,
    source: input.source ?? { kind: 'preset', preset }, geometry: drawingAffineFromFrame({ left: input.left ?? 0, top: input.top ?? 0, width, height }, input.rotation ?? 0), shapeData: data,
    ...(input.description !== undefined ? { description: input.description } : {}), ...(input.placement ? { placement: input.placement } : {}), ...(input.visible !== undefined ? { visible: input.visible } : {}), ...(input.selectable !== undefined ? { selectable: input.selectable } : {}) }, sheetId)
  return shapeWithAffineTransform(shape, { rotation: input.rotation ?? 0, flipX: input.flipX ?? false, flipY: input.flipY ?? false })
}
export function patchSheetShape(shape: SheetDrawingShapeDTO, patch: SheetShapePatch, axes: SheetImageAxes): SheetDrawingShapeDTO {
  assertSheetShapeJson(patch)
  const { clear, geometry, placement, ...fields } = patch, next: SheetDrawingShapeDTO = { ...shape, ...fields }
  for (const key of clear ?? []) { if (!['name', 'description', 'placement', 'shapeData'].includes(key)) throw new SheetShapeError('SHEET_SHAPE_PATCH', '未知形状清除字段。'); delete next[key] }
  let result = normalizeSheetShape(next, shape.sheetId)
  if (geometry) result = sheetShapeWithDrawingGeometry(result, geometry, axes)
  if (placement) result = sheetShapeWithPlacement(result, placement, axes)
  return result
}
/** Deep merge accepts only detached finite JSON. Null explicitly removes an
 * optional field; arrays and scalar fields replace their previous values. */
export function mergeSheetShapeData(data: SheetShapeData | undefined, patch: unknown): SheetShapeData {
  assertSheetShapeJson(patch)
  if (!patch || typeof patch !== 'object' || Array.isArray(patch)) throw new SheetShapeError('SHEET_SHAPE_PATCH', '形状数据补丁必须是对象。')
  const merge = (before: unknown, after: unknown): unknown => {
    if (!after || typeof after !== 'object' || Array.isArray(after)) return after
    const old = before && typeof before === 'object' && !Array.isArray(before) ? before as Record<string, unknown> : {}, result = new Map(Object.entries(old))
    for (const [key, value] of Object.entries(after)) { if (value === null) result.delete(key); else result.set(key, merge(Object.hasOwn(old, key) ? old[key] : undefined, value)) }
    return Object.fromEntries(result)
  }
  return normalizeSheetShapeData(merge(data ?? { version: 1 }, patch))
}
export function flipSheetShape(shape: SheetDrawingShapeDTO, horizontal: boolean, vertical: boolean, axes: SheetImageAxes): SheetDrawingShapeDTO {
  if (!horizontal && !vertical) return normalizeSheetShape(shape)
  const projected = { ...shape, geometry: sheetShapeDrawingGeometry(shape, axes) }, before = shapeAffineTransform(projected),
    next = shapeWithAffineTransform(projected, { flipX: horizontal ? !before.flipX : before.flipX, flipY: vertical ? !before.flipY : before.flipY })
  return sheetShapeWithDrawingGeometry(next, next.geometry, axes)
}
export function rotateSheetShape(shape: SheetDrawingShapeDTO, angle: number, axes: SheetImageAxes): SheetDrawingShapeDTO {
  const projected = { ...shape, geometry: sheetShapeDrawingGeometry(shape, axes) }, next = shapeWithAffineTransform(projected, { rotation: angle })
  return sheetShapeWithDrawingGeometry(next, next.geometry, axes)
}
/** Command-time relation validation; importing unknown source records remains
 * a separate adapter concern. Every bound index names a real target site. */
export function assertSheetShapeRelations(shapes: readonly SheetDrawingShapeDTO[]): void {
  const byId = new Map(shapes.map(shape => [shape.id, shape])), context = { shapes }
  for (const shape of shapes) for (const endpoint of [shape.shapeData?.connector?.start, shape.shapeData?.connector?.end]) if (endpoint?.shapeId !== undefined) {
    const target = byId.get(endpoint.shapeId)
    if (!target || target.id === shape.id || target.sheetId !== shape.sheetId) throw new SheetShapeError('SHEET_SHAPE_CONNECTION', '连接线目标缺失或不在同一工作表。')
    resolveSheetShapeConnection(target, endpoint.connectionIndex!, context)
  }
  for (const shape of shapes) if (shape.source.kind === 'preset' && shape.source.preset === 'smartArt' && !shape.shapeData?.smartArt) throw new SheetShapeError('SHEET_SHAPE_SMARTART', 'SmartArt宿主缺少逻辑图。')
}
export function changeSheetShapeType(shape: SheetDrawingShapeDTO, preset: string): SheetDrawingShapeDTO {
  if (!Object.hasOwn(SHEET_SHAPE_PRESET_GEOMETRY, preset)) throw new SheetShapeError('SHEET_SHAPE_PRESET', '形状类型不存在。')
  if (shape.shapeData?.connector || /Connector/.test(preset) || shape.source.kind === 'preset' && /Connector/.test(shape.source.preset)) throw new SheetShapeError('SHEET_SHAPE_TYPE', '连接线需要保留其连接类型。')
  const next = normalizeSheetShape({ ...shape, source: { kind: 'preset', preset } }, shape.sheetId)
  sheetShapeGeometry(next)
  return next
}
