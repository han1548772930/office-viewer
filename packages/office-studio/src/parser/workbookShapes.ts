import type { SpreadsheetSheet, WorkbookModel } from '../domain/model.ts'
import { assertSheetShapeJson, normalizeSheetShapes } from '../features/sheet-shapes/sheet-shape-model.ts'
import type { SheetDrawingState } from '../domain/sheet-drawings.ts'
import { materializeImportedSmartArt } from '../features/sheet-shapes/sheet-smart-art-import.ts'
import { hydrateImportedShapeMedia } from '../features/sheet-shapes/sheet-shape-import-media.ts'

/** Native sheet IDs are package identities. Rebind them after the canonical
 * importer has assigned the new document's worksheet IDs. */
export function applyImportedSheetShapes(sheet: SpreadsheetSheet, value: unknown): void {
  if (value === undefined || value === null) return
  if (!Array.isArray(value)) throw new TypeError('Office 形状列表无效。')
  assertSheetShapeJson(value)
  const canonical = normalizeSheetShapes(value.map(value => materializeImportedSmartArt(hydrateImportedShapeMedia(value))), value[0]?.sheetId ?? sheet.id)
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
/** Native chart authors retain their old source ID, while normalizing a new
 * workbook assigns new chart IDs. Rebind all mixed group refs together. */
export function rebindImportedShapeChartOwners(workbook: WorkbookModel, rawSheets: unknown): void {
  if (!Array.isArray(rawSheets)) return
  rawSheets.forEach((value, sheetIndex) => {
    const sheet = workbook.sheets[sheetIndex]
    if (!sheet || !value || typeof value !== 'object') return
    const charts = Reflect.get(value, 'charts')
    if (!Array.isArray(charts)) return
    const ids = new Map<string, string>()
    charts.forEach((value, chartIndex) => {
      if (!value || typeof value !== 'object') return
      const index = Number.isSafeInteger(Reflect.get(value, 'index')) ? Number(Reflect.get(value, 'index')) : chartIndex
      const current = `${Reflect.get(value, 'pivotTableId') ? 'pivot-' : ''}chart-${sheetIndex + 1}-${index + 1}`
      if (!workbook.charts?.some(chart => chart.id === current && chart.sheetId === sheet.id)) return
      const authored = Reflect.get(value, 'authored'), old = authored && typeof authored === 'object' ? Reflect.get(authored, 'id') : undefined
      if (typeof old === 'string') ids.set(old, current)
    })
    const ref = (value: SheetDrawingState['rootOrder'][number]) => value.kind === 'chart' && ids.has(value.id) ? { ...value, id: ids.get(value.id)! } : value
    const state = (value: SheetDrawingState): SheetDrawingState => ({ ...value, rootOrder: value.rootOrder.map(ref), groups: value.groups.map(group => ({ ...group, members: group.members.map(ref) })) })
    if (sheet.drawingState) sheet.drawingState = state(sheet.drawingState)
    const native = sheet.metadata?.nativeDrawingAnchors
    if (Array.isArray(native)) for (const anchor of native) {
      if (!anchor || typeof anchor !== 'object' || Array.isArray(anchor)) continue
      const owners = Reflect.get(anchor, 'nativeIdToShapeId')
      if (owners && typeof owners === 'object' && !Array.isArray(owners)) Reflect.set(anchor, 'nativeIdToShapeId', Object.fromEntries(Object.entries(owners).map(([nativeId, id]) => [nativeId, typeof id === 'string' ? ids.get(id) ?? id : id])))
      const retained = Reflect.get(anchor, 'retainedDrawingState')
      if (retained && typeof retained === 'object' && Reflect.get(retained, 'version') === 1) Reflect.set(anchor, 'retainedDrawingState', state(retained as SheetDrawingState))
    }
  })
}
