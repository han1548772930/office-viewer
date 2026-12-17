import { drawingAffineFrame, normalizeDrawingAffineGeometry } from '../../domain/drawing-affine.ts'
import type { SheetDrawingAffineGeometry, SheetDrawingShapeDTO } from '../../domain/sheet-drawings.ts'

/** An absent override preserves the original corner drag behavior. */
export function sheetShapeKeepRatio(shape?: SheetDrawingShapeDTO) {
  const value = shape?.metadata?.keepRatio
  return typeof value === 'boolean' ? value : undefined
}

export function sheetShapeRatioPatch(shape: SheetDrawingShapeDTO, keepRatio: boolean) {
  return { metadata: { ...shape.metadata, keepRatio } }
}

export function sheetDrawingPanelValues(frame: SheetDrawingAffineGeometry) {
  return { ...drawingAffineFrame(frame), angle: Math.atan2(frame.matrix.b, frame.matrix.a) * 180 / Math.PI }
}
export type SheetDrawingPanelField = keyof ReturnType<typeof sheetDrawingPanelValues>

/** Change the displayed frame in sheet pixels, retaining the native local dimensions and both basis directions. */
export function sheetDrawingPanelFrame(frame: SheetDrawingAffineGeometry, field: SheetDrawingPanelField, value: number, keepRatio: boolean) {
  const before = sheetDrawingPanelValues(frame)
  if (!Number.isFinite(value) || field === 'angle' && Math.abs(value) > 360) throw new RangeError('绘图属性值无效。')
  if (value === before[field] || field === 'angle' && (value - before.angle) % 360 === 0) return frame
  const next = { ...before, [field]: value }
  if (field === 'width' || field === 'height') {
    if (keepRatio) {
      if (field === 'width') next.height = value / before.width * before.height
      else next.width = value / before.height * before.width
    }
    if (next.width < 20 && next.width !== before.width || next.height < 20 && next.height !== before.height)
      throw new RangeError('绘图宽度和高度至少为 20 像素。')
  }
  const degrees = (next.angle - before.angle) % 360
  const angle = degrees * Math.PI / 180
  const cos = degrees % 90 === 0 ? Math.round(Math.cos(angle)) : Math.cos(angle)
  const sin = degrees % 90 === 0 ? Math.round(Math.sin(angle)) : Math.sin(angle)
  const { a, b, c, d } = frame.matrix, sx = next.width / before.width, sy = next.height / before.height
  const matrix = { a: (cos * a - sin * b) * sx, b: (sin * a + cos * b) * sx,
    c: (cos * c - sin * d) * sy, d: (sin * c + cos * d) * sy, e: 0, f: 0 }
  matrix.e = next.left + (next.width - matrix.a * frame.width - matrix.c * frame.height) / 2
  matrix.f = next.top + (next.height - matrix.b * frame.width - matrix.d * frame.height) / 2
  return normalizeDrawingAffineGeometry({ ...frame, matrix })
}
