import type { ShapeRenderInput } from '../../domain/sheet-shapes.ts'
import { drawingAffineFrame, drawingAffinePoint, multiplyDrawingAffine, normalizeDrawingAffineGeometry } from '../../domain/drawing-affine.ts'
import { assertSheetShapeJson, SheetShapeError } from './sheet-shape-model.ts'

export interface ShapeAffineTransform { left: number; top: number; width: number; height: number; rotation: number; flipX: boolean; flipY: boolean }
const linearKeys = ['a', 'b', 'c', 'd'] as const
/** Reflection has more than one equivalent rotation/flip decomposition. Keep
 * an authored decomposition while both column directions still match; grid
 * placement is allowed to apply positive scale to each local axis. */
export function shapeAffineTransform(shape: Pick<ShapeRenderInput, 'geometry' | 'metadata'>): ShapeAffineTransform {
  const m = shape.geometry.matrix, hint = shape.metadata?.officeShapeOrientation,
    record = hint && typeof hint === 'object' && !Array.isArray(hint) ? hint as Record<string, unknown> : {}, matrix = record.matrix,
    matches = record.version === 1 && typeof record.rotation === 'number' && Number.isFinite(record.rotation)
      && typeof record.flipX === 'boolean' && typeof record.flipY === 'boolean' && Array.isArray(matrix) && matrix.length === 4
      && matrix.every(value => typeof value === 'number' && Number.isFinite(value))
      && [[0, m.a, m.b], [2, m.c, m.d]].every(([index, x, y]) => {
        const first = Math.hypot(matrix[index!] as number, matrix[index! + 1] as number), second = Math.hypot(x!, y!)
        return first > 0 && second > 0 && Math.abs((matrix[index!] as number) / first - x! / second) < 1e-10 && Math.abs((matrix[index! + 1] as number) / first - y! / second) < 1e-10
      })
  return { ...drawingAffineFrame(shape.geometry), rotation: matches ? record.rotation as number : Math.atan2(m.b, m.a) * 180 / Math.PI,
    flipX: matches ? record.flipX as boolean : false, flipY: matches ? record.flipY as boolean : m.a * m.d - m.b * m.c < 0 }
}
/** A host supplies current projected geometry. Resize its matrix so numeric
 * custom paths, adjustment handles and connector fallback points retain one
 * local coordinate space. The host applies placement after this pure edit. */
export function shapeWithAffineTransform<T extends ShapeRenderInput>(shape: T, input: Partial<ShapeAffineTransform>): T {
  assertSheetShapeJson(input)
  for (const key of Object.keys(input)) if (!['left', 'top', 'width', 'height', 'rotation', 'flipX', 'flipY'].includes(key)) throw new SheetShapeError('SHEET_SHAPE_TRANSFORM', '未知形状变换字段。')
  const before = shapeAffineTransform(shape), next = { ...before, ...input }
  for (const key of ['left', 'top', 'width', 'height', 'rotation'] as const) if (typeof next[key] !== 'number' || !Number.isFinite(next[key])) throw new SheetShapeError('SHEET_SHAPE_TRANSFORM', '形状位置、尺寸或旋转角度无效。')
  if (next.width <= 0 || next.height <= 0 || typeof next.flipX !== 'boolean' || typeof next.flipY !== 'boolean') throw new SheetShapeError('SHEET_SHAPE_TRANSFORM', '形状尺寸或翻转状态无效。')
  const sx = next.width / before.width * (next.flipX === before.flipX ? 1 : -1), sy = next.height / before.height * (next.flipY === before.flipY ? 1 : -1),
    angle = (next.rotation - before.rotation) * Math.PI / 180, c = Math.cos(angle), s = Math.sin(angle),
    scaled = multiplyDrawingAffine(shape.geometry.matrix, { a: sx, b: 0, c: 0, d: sy, e: 0, f: 0 }),
    rotated = multiplyDrawingAffine({ a: c, b: s, c: -s, d: c, e: 0, f: 0 }, scaled), center = drawingAffinePoint(rotated, shape.geometry.width / 2, shape.geometry.height / 2),
    matrix = { ...rotated, e: rotated.e + next.left + next.width / 2 - center.x, f: rotated.f + next.top + next.height / 2 - center.y },
    geometry = normalizeDrawingAffineGeometry({ ...shape.geometry, matrix })
  return { ...shape, geometry, metadata: { ...shape.metadata, officeShapeOrientation: { version: 1, rotation: next.rotation, flipX: next.flipX, flipY: next.flipY, matrix: linearKeys.map(key => matrix[key]) } } }
}
