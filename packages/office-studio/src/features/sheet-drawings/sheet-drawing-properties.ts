import type { WorkbookModel } from '../../domain/model.ts'
import type { SheetDrawingProperties, SheetDrawingRef } from '../../domain/sheet-drawings.ts'
import { assertSheetShapeJson } from '../sheet-shapes/sheet-shape-model.ts'
import { drawingGraph, drawingRefKey } from '../drawing-groups/index.ts'
import type { SheetDrawingScene } from '../drawing-groups/index.ts'

export type SheetDrawingPropertiesPatch = { [K in keyof SheetDrawingProperties]?: SheetDrawingProperties[K] | null }
export function normalizeSheetDrawingPropertiesPatch(value: unknown): SheetDrawingPropertiesPatch {
  assertSheetShapeJson(value)
  if (!value || typeof value !== 'object' || Array.isArray(value)) throw new TypeError('绘图属性必须是对象。')
  const result: SheetDrawingPropertiesPatch = {}
  for (const [key, entry] of Object.entries(value)) {
    if (!['name', 'description', 'visible', 'selectable'].includes(key) || entry !== null && (key === 'visible' || key === 'selectable' ? typeof entry !== 'boolean' : typeof entry !== 'string' || entry.length > 16384)) throw new TypeError('绘图属性类型或字段无效。')
    Object.assign(result, { [key]: entry })
  }
  return result
}
export function readSheetDrawingAuthor(workbook: WorkbookModel, sheetId: string, ref: SheetDrawingRef): (SheetDrawingProperties & { id: string }) | undefined {
  const sheet = workbook.sheets.find(sheet => sheet.id === sheetId)
  if (!sheet) return
  if (ref.kind === 'shape') return sheet.shapes?.find(value => value.id === ref.id)
  if (ref.kind === 'image') return sheet.images?.find(value => value.id === ref.id)
  if (ref.kind === 'chart') return workbook.charts?.find(value => value.sheetId === sheetId && value.id === ref.id)
  if (ref.kind === 'slicer' || ref.kind === 'timeline') return workbook.slicers?.find(value => value.hostSheetId === sheetId && value.id === ref.id && value.type === ref.kind)
  return sheet.drawingState?.groups.find(value => value.id === ref.id)
}
export function patchSheetDrawingProperties(workbook: WorkbookModel, sheetId: string, refs: readonly SheetDrawingRef[], patch: SheetDrawingPropertiesPatch): void {
  const accepted = normalizeSheetDrawingPropertiesPatch(patch), authors = refs.map(ref => readSheetDrawingAuthor(workbook, sheetId, ref))
  if (authors.some(author => !author)) throw new Error('绘图对象已移除。')
  for (const author of authors) {
    for (const [key, entry] of Object.entries(accepted)) { if (entry === null) delete author![key as keyof SheetDrawingProperties]; else Object.assign(author!, { [key]: entry }) }
    const revision = author && 'revision' in author ? author.revision : undefined; if (typeof revision === 'number') Object.assign(author!, { revision: revision + 1 })
  }
}
export function effectiveSheetDrawingProperties(scene: SheetDrawingScene, ref: SheetDrawingRef): SheetDrawingProperties {
  const graph = drawingGraph(scene), raw = ref.kind === 'group' ? graph.groups.get(ref.id) : graph.objects.get(drawingRefKey(ref)), result: SheetDrawingProperties = { name: raw?.name, description: raw?.description, visible: raw?.visible, selectable: raw?.selectable }
  let parentId = graph.parents.get(drawingRefKey(ref))
  while (parentId) { const group = graph.groups.get(parentId); if (group?.visible === false) result.visible = false; if (group?.selectable === false) result.selectable = false; parentId = graph.parents.get(drawingRefKey({ kind: 'group', id: parentId })) }
  return result
}
