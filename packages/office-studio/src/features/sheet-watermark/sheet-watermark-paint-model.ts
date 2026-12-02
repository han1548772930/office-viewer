import type { SheetWatermarkShapePaint, SheetWatermarkTextPaint } from '../../domain/sheet-watermark.ts'
import { normalizeShapeRenderInput, normalizeSheetShapeData } from '../sheet-shapes/sheet-shape-model.ts'

export function normalizeSheetWatermarkTextPaint(value: unknown): SheetWatermarkTextPaint {
  if (!value || typeof value !== 'object' || Array.isArray(value) || Object.keys(value).some(key => !['fill', 'stroke', 'effects'].includes(key))) throw new TypeError('水印文字绘图属性无效。')
  const data = normalizeSheetShapeData({ version: 1, ...value }), { version: _version, ...paint } = data
  return paint
}
export function normalizeSheetWatermarkShapePaint(value: unknown): SheetWatermarkShapePaint {
  if (!value || typeof value !== 'object' || Array.isArray(value) || Object.keys(value).some(key => !['source', 'fill', 'stroke', 'effects'].includes(key))) throw new TypeError('水印形状绘图属性无效。')
  const { source, ...paint } = value as Record<string, unknown>
  const data = normalizeSheetWatermarkTextPaint(paint)
  if (source === undefined) return data
  const shape = normalizeShapeRenderInput({ id: 'watermark-paint', geometry: { width: 1, height: 1, matrix: { a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 } }, source })
  return { ...data, source: shape.source }
}
