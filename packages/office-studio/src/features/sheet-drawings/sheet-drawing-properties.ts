import type { WorkbookModel } from '../../domain/model.ts'
import type { SheetDrawingProperties, SheetDrawingRef, SheetDrawingShapeDTO } from '../../domain/sheet-drawings.ts'
import { assertSheetShapeJson } from '../sheet-shapes/sheet-shape-model.ts'
import { drawingGraph, drawingRefKey } from '../drawing-groups/index.ts'
import type { SheetDrawingScene, SheetDrawingSceneInput } from '../drawing-groups/index.ts'
import { resolveSlicerViewName } from '../slicer/slicer-settings.ts'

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
  // Resolve every effective control name before mutating any author. Clearing a
  // name can expose an existing caption that collides with another control.
  if (accepted.name !== undefined) {
    const controls = new Set(refs.filter(ref => ref.kind === 'slicer' || ref.kind === 'timeline').map(ref => ref.id))
    const pending = workbook.slicers?.filter(control => controls.has(control.id)) ?? []
    const others = workbook.slicers?.filter(control => !controls.has(control.id)) ?? []
    for (const control of pending) {
      const name = accepted.name ?? control.caption ?? control.id
      resolveSlicerViewName({ ...workbook, slicers: others }, name, true)
      others.push({ ...control, name })
    }
  }
  for (const [index, author] of authors.entries()) {
    const ref = refs[index]!
    let changed = false
    for (const [key, entry] of Object.entries(accepted)) { const property = key as keyof SheetDrawingProperties; if (entry === null) { if (author![property] !== undefined) { delete author![property]; changed = true } } else if (author![property] !== entry) { Object.assign(author!, { [key]: entry }); changed = true } }
    const revision = author && 'revision' in author ? author.revision : undefined; if (changed && typeof revision === 'number') Object.assign(author!, { revision: revision + 1 })
    if (changed && ref.kind === 'group') workbook.sheets.find(sheet => sheet.id === sheetId)!.drawingState!.revision++
  }
}
export interface SheetDrawingObjectEntry extends SheetDrawingProperties { shapeType?: 'connector' | 'smartArt' | 'text' | 'shape'; ref: SheetDrawingRef; depth: number; available: boolean; label: string }
export function sheetLayerShapeType(shape: SheetDrawingShapeDTO): NonNullable<SheetDrawingObjectEntry['shapeType']> {
  const data = shape.shapeData
  return data?.smartArt ? 'smartArt' : data?.connector ? 'connector' : data?.isTextBox ? 'text' : 'shape'
}
export function sheetDrawingObjectEntries(workbook: WorkbookModel, sheetId: string, scene: SheetDrawingScene): SheetDrawingObjectEntry[] {
  const result: SheetDrawingObjectEntry[] = [], groups = new Map(scene.state.groups.map(group => [group.id, group])), labels = { shape: '形状', image: '图片', chart: '图表', slicer: '切片器', timeline: '时间线', group: '组合' }
  const visit = (ref: SheetDrawingRef, depth: number) => {
    const author = readSheetDrawingAuthor(workbook, sheetId, ref); if (!author) return
    const object = scene.objects.find(object => object.ref.kind === ref.kind && object.ref.id === ref.id)
    result.push({ ref: { ...ref }, depth, ...(ref.kind === 'shape' ? { shapeType: sheetLayerShapeType(author as SheetDrawingShapeDTO) } : {}), label: labels[ref.kind], available: object?.available !== false, ...Object.fromEntries(['name', 'description', 'visible', 'selectable'].filter(key => Object.hasOwn(author, key)).map(key => [key, author[key as keyof SheetDrawingProperties]])) })
    if (ref.kind === 'group') for (const child of [...groups.get(ref.id)!.members].reverse()) visit(child, depth + 1)
  }
  for (const ref of [...scene.state.rootOrder].reverse()) visit(ref, 0)
  return result
}
export function effectiveSheetDrawingProperties(scene: SheetDrawingSceneInput, ref: SheetDrawingRef): SheetDrawingProperties {
  const graph = drawingGraph(scene), raw = ref.kind === 'group' ? graph.groups.get(ref.id) : graph.objects.get(drawingRefKey(ref)), result: SheetDrawingProperties = { name: raw?.name, description: raw?.description, visible: raw?.visible, selectable: raw?.selectable }
  let parentId = graph.parents.get(drawingRefKey(ref))
  while (parentId) { const group = graph.groups.get(parentId); if (group?.visible === false) result.visible = false; if (group?.selectable === false) result.selectable = false; parentId = graph.parents.get(drawingRefKey({ kind: 'group', id: parentId })) }
  return result
}
