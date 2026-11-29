import type { SpreadsheetSheet } from '../domain/model.ts'
import { assertSheetShapeJson, normalizeSheetShapes } from '../features/sheet-shapes/sheet-shape-model.ts'
import type { SheetDrawingState } from '../domain/sheet-drawings.ts'

/** Native sheet IDs are package identities. Rebind them after the canonical
 * importer has assigned the new document's worksheet IDs. */
export function applyImportedSheetShapes(sheet: SpreadsheetSheet, value: unknown): void {
  if (value === undefined || value === null) return
  if (!Array.isArray(value)) throw new TypeError('Office 形状列表无效。')
  assertSheetShapeJson(value)
  const canonical = normalizeSheetShapes(value, value[0]?.sheetId ?? sheet.id)
  sheet.shapes = normalizeSheetShapes(canonical.map(shape => ({ ...shape, sheetId: sheet.id })), sheet.id)
}
export function applyImportedNativeDrawingAnchors(sheet: SpreadsheetSheet, value: unknown): void {
  if (value === undefined || value === null) return
  assertSheetShapeJson(value)
  if (!Array.isArray(value) || value.some(entry => entry?.version !== 1 || typeof entry.anchorXml !== 'string' || !Array.isArray(entry.resources))) {
    throw new TypeError('Office 原生绘图容器来源无效。')
  }
  sheet.metadata = { ...sheet.metadata, nativeDrawingAnchors: JSON.parse(JSON.stringify(value)) }
}
export function applyImportedShapeDrawingState(sheet: SpreadsheetSheet, value: unknown): void {
  if (value === undefined || value === null) return
  assertSheetShapeJson(value)
  if (typeof value !== 'object' || (value as Record<string, unknown>).version !== 1) throw new TypeError('Office 形状组合状态无效。')
  // The normalizer supplies structural/ownership validation once all imported
  // chart/image/shape leaves have entered the same canonical workbook.
  sheet.drawingState = JSON.parse(JSON.stringify(value)) as SheetDrawingState
}
