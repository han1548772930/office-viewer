import type { SheetShapeTextWarp, SheetShapePresetGeometry } from '../../domain/sheet-shapes.ts'
import definitions from './data/drawingml-text-warps.json'

export const SHEET_SHAPE_TEXT_WARPS = definitions as Readonly<Record<string, SheetShapePresetGeometry>>
export const SHEET_SHAPE_TEXT_WARP_PRESETS = ['textNoShape', ...Object.keys(SHEET_SHAPE_TEXT_WARPS)] as const
export function normalizeSheetShapeTextWarp(raw: unknown): SheetShapeTextWarp {
  if (!raw || typeof raw !== 'object' || Array.isArray(raw) || Object.keys(raw).some(key => !['preset', 'adjustments'].includes(key))) throw new TypeError('文字变形属性无效。')
  const value = raw as Record<string, unknown>
  if (typeof value.preset !== 'string' || !SHEET_SHAPE_TEXT_WARP_PRESETS.includes(value.preset)) throw new TypeError('未知 DrawingML 文字变形。')
  if (value.adjustments === undefined) return { preset: value.preset }
  if (!value.adjustments || typeof value.adjustments !== 'object' || Array.isArray(value.adjustments) || Object.keys(value.adjustments).length > 1024) throw new TypeError('文字变形调整值无效。')
  const adjustments: Record<string, number> = Object.create(null)
  for (const [name, entry] of Object.entries(value.adjustments)) {
    if (!name.trim() || name.length > 1024 || typeof entry !== 'number' || !Number.isFinite(entry) || Math.abs(entry) > 2147483647) throw new TypeError('文字变形调整值无效。')
    adjustments[name] = entry
  }
  return { preset: value.preset, adjustments }
}
