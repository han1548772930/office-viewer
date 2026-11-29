import type { OfficeStudio } from './office-studio.ts'
import type { Disposable } from './events.ts'
import type { WorkbookModel } from '../domain/model.ts'
import type { SheetDrawingRef, SheetDrawingShapeDTO } from '../domain/sheet-drawings.ts'
import type { SheetShapeData, SheetShapeText, SheetSmartArtData } from '../domain/sheet-shapes.ts'
import { cloneModel } from '../domain/serialization.ts'
import { assertSheetShapeRelations, changeSheetShapeType, createSheetShape, flipSheetShape, mergeSheetShapeData, patchSheetShape, rotateSheetShape,
  type SheetShapeCreateInput, type SheetShapePatch } from '../features/sheet-shapes/sheet-shape-authoring.ts'
import { assertSheetShapeJson, normalizeSheetShapeData, normalizeSheetShapes, SheetShapeError } from '../features/sheet-shapes/sheet-shape-model.ts'
import { sheetClipboardObjectAxes } from '../features/sheet-workbench/sheet-clipboard-object-geometry.ts'
import { canViewProtectedRanges } from '../features/sheet-protection/range-protection.ts'
import { createSheetDrawingScene, reconcileSheetDrawingState } from '../features/sheet-drawings/sheet-drawing-host.ts'
import { resolveSheetRangeCommandTarget } from './sheet-range-editor-commands.ts'
import { getSheetDrawingSelection, setSheetDrawingSelection } from './sheet-drawing-selection.ts'
import { requestSheetShapeEditor, clearSheetShapeEditors, type SheetShapeUiRequest } from './sheet-shape-editors.ts'
import { toExcelWorkbookView } from '../services/excelViewAdapter.ts'
import { sheetSmartArtPresentationShapes } from '../features/sheet-shapes/sheet-smart-art-presentation.ts'
import { applySheetShapeQuickStyle } from '../features/sheet-shapes/sheet-shape-quick-styles.ts'
import { detachSheetShapeConnections } from '../features/sheet-shapes/sheet-shape-connectors.ts'
import { sheetShapeDrawingGeometry } from '../features/sheet-shapes/sheet-shape-placement.ts'
import { sheetShapeDependencyRanges, sheetShapeDependentIds, sheetShapeReferencedIds } from '../features/sheet-shapes/sheet-shape-dependencies.ts'
import { patchSheetShapeText } from '../features/sheet-shapes/sheet-shape-text-edit.ts'
import { applySheetSmartArtOperation, layoutSheetSmartArt, type SheetSmartArtOperation } from '../features/sheet-shapes/sheet-smart-art.ts'
import { sheetSmartArtThemeFromShape } from '../features/sheet-shapes/sheet-smart-art-theme.ts'
import { registerSheetDrawingPropertiesCommand } from './sheet-drawing-property-commands.ts'
import { sheetSmartArtStableId } from '../features/sheet-shapes/sheet-smart-art-id.ts'

export const SHEET_SHAPE_COMMANDS = {
  insert: 'sheet.command.insert-shape', menuInsert: 'sheet.command.menu-insert-shape', update: 'sheet.command.update-shape-data',
  drawingData: 'sheet.command.set-shape-drawing-data', flip: 'sheet.command.toggle-shape-flip', rotate: 'sheet.command.set-shape-rotate',
  vertical: 'sheet.command.set-shape-text-vertical-toggle', connector: 'sheet.command.update-connector-relation', lineResize: 'sheet.command.update-line-shape-resize',
  text: 'sheet.command.set-shape-text', changeType: 'sheet.operation.update-shape-type', quickStyle: 'sheet.operation.apply-shape-quick-style',
  objects: 'sheet.operation.open-shape-object-list-panel', format: 'sheet.operation.open-sheet-shape-format-panel', closeFormat: 'sheet.operation.close-sheet-shape-format-panel',
  editText: 'sheet.operation.edit-shape-text', floating: 'shape-editor.operation.toggle-floating-toolbar',
  convertSmartArt: 'sheet.command.convert-smart-art-to-shapes',
  smartArt: 'sheet.command.update-smart-art',
} as const
export interface SheetShapeCommandInput {
  unitId?: string; sheetId?: string; subUnitId?: string; shapeId?: string; shapeIds?: string[]
  create?: SheetShapeCreateInput; shapes?: SheetDrawingShapeDTO[]; shapeType?: string; value?: string; shapeData?: SheetShapeData | Record<string, unknown>
  replaceShapeData?: boolean; patch?: SheetShapePatch; text?: SheetShapeText; textPatch?: Partial<Omit<SheetShapeText, 'text' | 'document' | 'runs'>>
  flipH?: boolean; flipV?: boolean; rotation?: number; angle?: number
  enhanceParams?: { startArrow?: boolean; endArrow?: boolean; horizontal?: boolean; vertical?: boolean }
  expectedRevision?: number; expectedHistoryGeneration?: number; host?: { unitId: string; sheetId: string }; signal?: AbortSignal
  expectedSelection?: SheetDrawingRef[]
  conversionIds?: string[]
  presetId?: string
  smartArtOperations?: SheetSmartArtOperation[]
  smartArtPrepared?: {data:SheetSmartArtData;authorSignature:string;operationSignature:string;themeSignature:string}
}
type ShapeMutationId = typeof SHEET_SHAPE_COMMANDS[keyof typeof SHEET_SHAPE_COMMANDS]
export function sheetShapeCommandInput(value: unknown): SheetShapeCommandInput {
  if (value === undefined) return {}
  if (!value || typeof value !== 'object' || Array.isArray(value) || ![Object.prototype, null].includes(Object.getPrototypeOf(value))) throw new SheetShapeError('SHEET_SHAPE_COMMAND', '形状命令参数必须是普通对象。')
  const fields = Object.getOwnPropertyDescriptors(value)
  for (const field of Object.values(fields)) if (!field.enumerable || !('value' in field)) throw new SheetShapeError('SHEET_SHAPE_COMMAND', '形状命令不接受getter或隐藏属性。')
  if (Object.getOwnPropertySymbols(value).length) throw new SheetShapeError('SHEET_SHAPE_COMMAND', '形状命令不接受Symbol字段。')
  const result = Object.fromEntries(Object.entries(fields).filter(([, field]) => field.value !== undefined).map(([key, field]) => [key, field.value])) as SheetShapeCommandInput
  const { signal, ...dto } = result
  // No nested property is read before this descriptor walk. AbortSignal is
  // the only platform object, captured separately by identity and state.
  assertSheetShapeJson(dto)
  for (const key of ['unitId', 'sheetId', 'subUnitId', 'shapeId'] as const) if (result[key] !== undefined && (typeof result[key] !== 'string' || !result[key]!.trim() || result[key]!.length > 1024)) throw new SheetShapeError('SHEET_SHAPE_COMMAND', '形状命令标识无效。')
  if (result.sheetId !== undefined && result.subUnitId !== undefined && result.sheetId !== result.subUnitId) throw new SheetShapeError('SHEET_SHAPE_COMMAND', '形状命令宿主不一致。')
  for (const key of ['expectedRevision', 'expectedHistoryGeneration'] as const) if (result[key] !== undefined && (!Number.isSafeInteger(result[key]) || result[key]! < 0)) throw new SheetShapeError('SHEET_SHAPE_COMMAND', '形状命令版本无效。')
  for (const key of ['flipH', 'flipV', 'replaceShapeData'] as const) if (result[key] !== undefined && typeof result[key] !== 'boolean') throw new SheetShapeError('SHEET_SHAPE_COMMAND', '形状命令布尔字段无效。')
  if (result.shapeIds !== undefined && (!Array.isArray(result.shapeIds) || result.shapeIds.length > 10000 || result.shapeIds.some(id => typeof id !== 'string' || !id.trim()) || new Set(result.shapeIds).size !== result.shapeIds.length)) throw new SheetShapeError('SHEET_SHAPE_COMMAND', '形状目标列表无效。')
  if (signal !== undefined && !(signal instanceof AbortSignal)) throw new SheetShapeError('SHEET_SHAPE_COMMAND', '形状取消信号无效。')
  return { ...JSON.parse(JSON.stringify(dto)) as SheetShapeCommandInput, ...(signal ? { signal } : {}) }
}
function targetOf(api: OfficeStudio, input: SheetShapeCommandInput, edit = true) {
  const target = resolveSheetRangeCommandTarget(api, input), revision = api.getWorkbookRevision(target.unitId), generation = api.editor.history.captureSavepoint(target.unitId).generation, userId = api.currentUserId
  const current = () => {
    if (input.signal?.aborted) throw new DOMException('形状操作已取消。', 'AbortError')
    if (api.isDisposed || api.getWorkbookModel(target.unitId) !== target.workbook || api.getWorkbookRevision(target.unitId) !== revision || api.currentUserId !== userId
      || api.editor.history.captureSavepoint(target.unitId).generation !== generation || input.expectedRevision !== undefined && input.expectedRevision !== revision
      || input.expectedHistoryGeneration !== undefined && input.expectedHistoryGeneration !== generation) throw new SheetShapeError('SHEET_SHAPE_STALE', '形状目标或历史已更改。')
    if (input.host && (input.host.unitId !== target.unitId || input.host.sheetId !== target.sheetId || api.activeWorkbookId !== target.unitId || api.editor.state.activeKind !== 'workbook' || target.workbook.activeSheetId !== target.sheetId)) throw new SheetShapeError('SHEET_SHAPE_HOST', '形状编辑宿主已切换。')
    if (input.expectedSelection && JSON.stringify(input.expectedSelection) !== JSON.stringify(getSheetDrawingSelection(api, target.unitId, target.sheetId))) throw new SheetShapeError('SHEET_SHAPE_STALE', '形状编辑选区已更改。')
    api.assertCanViewWorksheet(target.unitId, target.sheetId); if (edit) api.assertCanEditWorksheet(target.unitId, target.sheetId)
  }
  current(); return { ...target, revision, generation, current }
}
function selectedIds(api: OfficeStudio, input: SheetShapeCommandInput, target: ReturnType<typeof targetOf>): string[] {
  const ids = input.shapeIds ?? (input.shapeId ? [input.shapeId] : getSheetDrawingSelection(api, target.unitId, target.sheetId).filter(ref => ref.kind === 'shape').map(ref => ref.id))
  for (const id of ids) if (!target.sheet.shapes?.some(shape => shape.id === id)) throw new SheetShapeError('SHEET_SHAPE_NOT_FOUND', '目标形状不存在。')
  return ids
}
function editShape(shape: SheetDrawingShapeDTO, id: ShapeMutationId, input: SheetShapeCommandInput, axes: ReturnType<typeof sheetClipboardObjectAxes>, userId: string): SheetDrawingShapeDTO {
  if (id === SHEET_SHAPE_COMMANDS.smartArt || input.smartArtOperations) {
    let smartArt = shape.shapeData?.smartArt
    if (!smartArt || !input.smartArtOperations?.length) throw new SheetShapeError('SHEET_SHAPE_SMARTART', 'SmartArt命令缺少逻辑图或编辑操作。')
    const theme = sheetSmartArtThemeFromShape(shape)
    if (input.smartArtPrepared) {
      if (input.smartArtPrepared.authorSignature !== sheetSmartArtStableId('smart-art-author', JSON.stringify(smartArt))
        || input.smartArtPrepared.operationSignature !== sheetSmartArtStableId('smart-art-operations', JSON.stringify(input.smartArtOperations))
        || input.smartArtPrepared.themeSignature !== (theme?.sourceSignature ?? '')) throw new SheetShapeError('SHEET_SHAPE_STALE', 'SmartArt计算作者、操作或主题已变化。')
      smartArt = normalizeSheetShapeData({ version: 1, smartArt: input.smartArtPrepared.data }).smartArt!
    } else {
      for (const operation of input.smartArtOperations) smartArt = applySheetSmartArtOperation(smartArt, operation, { userId, theme })
      if (smartArt.structureDirty) smartArt = layoutSheetSmartArt(smartArt, { ...smartArt.viewport, userId, theme })
    }
    return patchSheetShape(shape, { shapeData: { ...shape.shapeData!, smartArt } }, axes)
  }
  if (id === SHEET_SHAPE_COMMANDS.quickStyle) return patchSheetShape(shape, { shapeData: applySheetShapeQuickStyle(shape.shapeData, input.presetId ?? input.value ?? '', shape.shapeData?.connector || shape.source.kind === 'preset' && /(?:^line|Connector)/.test(shape.source.preset) ? 'line' : 'shape') }, axes)
  if (id === SHEET_SHAPE_COMMANDS.flip) return flipSheetShape(shape, input.flipH === true, input.flipV === true, axes)
  if (id === SHEET_SHAPE_COMMANDS.rotate) return rotateSheetShape(shape, input.rotation ?? input.angle ?? Number.NaN, axes)
  if (id === SHEET_SHAPE_COMMANDS.changeType) return changeSheetShapeType(shape, input.shapeType ?? input.value ?? '')
  if (id === SHEET_SHAPE_COMMANDS.text || id === SHEET_SHAPE_COMMANDS.vertical) {
    const text = id === SHEET_SHAPE_COMMANDS.text ? input.text ?? (input.textPatch ? patchSheetShapeText(shape.shapeData?.text ?? { text: '' }, input.textPatch, userId) : undefined) : { ...shape.shapeData?.text, text: shape.shapeData?.text?.text ?? '', direction: shape.shapeData?.text?.direction === 'vertical' ? 'horizontal' as const : 'vertical' as const }
    if (!text) throw new SheetShapeError('SHEET_SHAPE_TEXT', '形状文字数据缺失。')
    return patchSheetShape(shape, { shapeData: mergeSheetShapeData(shape.shapeData, { text }) }, axes)
  }
  if (input.patch) return patchSheetShape(shape, input.patch, axes)
  if (input.shapeData) return patchSheetShape(shape, { shapeData: input.replaceShapeData ? normalizeSheetShapeData(input.shapeData) : mergeSheetShapeData(shape.shapeData, input.shapeData) }, axes)
  throw new SheetShapeError('SHEET_SHAPE_COMMAND', '形状命令缺少实际更新数据。')
}
export function runSheetShapeCommand(api: OfficeStudio, id: ShapeMutationId, raw?: SheetShapeCommandInput): boolean {
  const input = sheetShapeCommandInput(raw), target = targetOf(api, input), axes = sheetClipboardObjectAxes(target.workbook, target.sheet), inserting = id === SHEET_SHAPE_COMMANDS.insert || id === SHEET_SHAPE_COMMANDS.menuInsert
  const selected = inserting ? [] : selectedIds(api, input, target)
  if (!inserting && !selected.length) return false
  let shapes: SheetDrawingShapeDTO[], affectedIds: string[], convertedIds: string[] = []
  if (inserting) {
    const preset = input.shapeType ?? input.value ?? 'rect', catalog = input.create?.catalogId,
      range = target.ranges[0], from = range ? { left: axes.columns.offset(range.startCol), top: axes.rows.offset(range.startRow) } : { left: 0, top: 0 },
      create = { ...from, ...input.create, ...(catalog ? {} : { preset }), ...(input.shapeData ? { shapeData: normalizeSheetShapeData(input.shapeData) } : {}) },
      added = input.shapes ? normalizeSheetShapes(input.shapes, target.sheetId) : [createSheetShape(target.sheetId, create, target.sheet.shapes)]
    const existing = new Set(createSheetDrawingScene(target.workbook, target.sheetId).objects.map(object => object.ref.id))
    for (const group of target.sheet.drawingState?.groups ?? []) existing.add(group.id)
    if (added.some(shape => existing.has(shape.id))) throw new SheetShapeError('SHEET_SHAPE_ID_CONFLICT', '形状ID与已有绘图冲突。')
    shapes = [...target.sheet.shapes ?? [], ...added]; affectedIds = added.map(shape => shape.id)
  } else if (id === SHEET_SHAPE_COMMANDS.convertSmartArt) {
    if (selected.length !== 1) throw new SheetShapeError('SHEET_SHAPE_SMARTART', '一次只能转换一个SmartArt对象。')
    const shape = target.sheet.shapes!.find(shape => shape.id === selected[0])!, smartArt = shape.shapeData?.smartArt
    if (!smartArt) throw new SheetShapeError('SHEET_SHAPE_SMARTART', '目标对象不是SmartArt。')
    if (input.conversionIds && (input.conversionIds.length !== smartArt.presentationOrder.length || input.conversionIds.some(id => typeof id !== 'string' || !id.trim()) || new Set(input.conversionIds).size !== input.conversionIds.length)) throw new SheetShapeError('SHEET_SHAPE_SMARTART', 'SmartArt转换ID列表无效。')
    const added = sheetSmartArtPresentationShapes(shape, input.conversionIds ?? smartArt.presentationOrder.map(() => crypto.randomUUID()))
    const existing = new Set(createSheetDrawingScene(target.workbook, target.sheetId).objects.map(object => object.ref.id))
    if (added.some(shape => existing.has(shape.id))) throw new SheetShapeError('SHEET_SHAPE_ID_CONFLICT', 'SmartArt转换ID与已有绘图冲突。')
    const originals = target.sheet.shapes ?? [], byId = new Map(originals.map(shape => [shape.id, shape])), detached = detachSheetShapeConnections(originals, new Set([shape.id]), { shapes: originals, geometry: owner => sheetShapeDrawingGeometry(byId.get(owner.id)!, axes) }), replacements = new Map(detached.map(shape => [shape.id, shape]))
    shapes = originals.flatMap(candidate => candidate.id === shape.id ? added : [replacements.get(candidate.id)!]); convertedIds = added.map(shape => shape.id); affectedIds = [shape.id, ...convertedIds]
  } else { const ids = new Set(selected); shapes = (target.sheet.shapes ?? []).map(shape => ids.has(shape.id) ? editShape(shape, id, input, axes, api.currentUserId) : shape); affectedIds = selected }
  assertSheetShapeRelations(shapes)
  const candidate: WorkbookModel = { ...target.workbook, sheets: target.workbook.sheets.map(sheet => sheet.id === target.sheetId ? { ...sheet, shapes } : sheet) }
  if (id === SHEET_SHAPE_COMMANDS.convertSmartArt) {
    const state = cloneModel(createSheetDrawingScene(target.workbook, target.sheetId).state), replacements = convertedIds.map(id => ({ kind: 'shape' as const, id })), replace = (refs: typeof state.rootOrder) => refs.flatMap(ref => ref.kind === 'shape' && ref.id === selected[0] ? replacements : [ref])
    state.rootOrder = replace(state.rootOrder); for (const group of state.groups) group.members = replace(group.members)
    state.revision++; candidate.sheets.find(sheet => sheet.id === target.sheetId)!.drawingState = state
  }
  reconcileSheetDrawingState(candidate, target.sheetId)
  const affected = sheetShapeDependentIds(target.sheet.shapes ?? [], affectedIds)
  for (const id of sheetShapeDependentIds(shapes, affectedIds)) affected.add(id)
  const refs = affectedIds.map(id => ({ kind: 'shape' as const, id })), ranges = [...sheetShapeDependencyRanges(target.workbook, target.sheetId, affected), ...sheetShapeDependencyRanges(candidate, target.sheetId, affected)],
    referenced = new Set([...sheetShapeReferencedIds(target.sheet.shapes ?? [], affected), ...sheetShapeReferencedIds(shapes, affected)]),
    viewRanges = [...ranges, ...sheetShapeDependencyRanges(target.workbook, target.sheetId, referenced), ...sheetShapeDependencyRanges(candidate, target.sheetId, referenced)]
  if (!canViewProtectedRanges(target.sheet, viewRanges, api.currentUserId)) throw new SheetShapeError('SHEET_SHAPE_PERMISSION', '没有查看形状和连接目标完整范围的权限。')
  for (const range of ranges) api.assertCanEditRange(target.unitId, target.sheetId, range)
  target.current()
  if (JSON.stringify(target.sheet.shapes ?? []) === JSON.stringify(shapes)) return false
  const nextSheet = candidate.sheets.find(sheet => sheet.id === target.sheetId)!, label = inserting ? '插入形状' : id === SHEET_SHAPE_COMMANDS.convertSmartArt ? '将SmartArt转换为形状' : id === SHEET_SHAPE_COMMANDS.flip ? '翻转形状' : id === SHEET_SHAPE_COMMANDS.rotate ? '旋转形状' : id === SHEET_SHAPE_COMMANDS.text ? '编辑形状文字' : '设置形状'
  const changed = api.commitWorkbook(target.unitId, label, model => { target.current(); const sheet = model.sheets.find(sheet => sheet.id === target.sheetId)!; sheet.shapes = cloneModel(shapes); sheet.drawingState = cloneModel(nextSheet.drawingState) },
    { expectedRevision: target.revision, expectedHistoryGeneration: target.generation, recalculate: false, preserveStyleInheritance: true, prepareView: model => { toExcelWorkbookView(model) } })
  if (changed && !api.isDisposed && api.getWorkbookRevision(target.unitId) === target.revision + 1 && !input.signal?.aborted) setSheetDrawingSelection(api, target.unitId, target.sheetId, id === SHEET_SHAPE_COMMANDS.convertSmartArt ? convertedIds.map(id => ({ kind: 'shape' as const, id })) : refs)
  return changed
}
export function registerSheetShapeCommands(api: OfficeStudio): Disposable {
  const registrations: Disposable[] = [registerSheetDrawingPropertiesCommand(api)]
  for (const id of [SHEET_SHAPE_COMMANDS.insert, SHEET_SHAPE_COMMANDS.menuInsert, SHEET_SHAPE_COMMANDS.update, SHEET_SHAPE_COMMANDS.drawingData, SHEET_SHAPE_COMMANDS.flip, SHEET_SHAPE_COMMANDS.rotate,
    SHEET_SHAPE_COMMANDS.vertical, SHEET_SHAPE_COMMANDS.connector, SHEET_SHAPE_COMMANDS.lineResize, SHEET_SHAPE_COMMANDS.text, SHEET_SHAPE_COMMANDS.changeType, SHEET_SHAPE_COMMANDS.convertSmartArt, SHEET_SHAPE_COMMANDS.quickStyle, SHEET_SHAPE_COMMANDS.smartArt] as const) registrations.push(api.registerCommand<SheetShapeCommandInput | undefined, boolean>(id, input => runSheetShapeCommand(api, id, input)))
  for (const [id, kind, close] of [
    [SHEET_SHAPE_COMMANDS.objects, 'objects', false], [SHEET_SHAPE_COMMANDS.format, 'format', false], [SHEET_SHAPE_COMMANDS.closeFormat, 'format', true],
    [SHEET_SHAPE_COMMANDS.editText, 'text', false], [SHEET_SHAPE_COMMANDS.floating, 'toggle-toolbar', false],
  ] as const) registrations.push(api.registerCommand<SheetShapeCommandInput | undefined, boolean>(id, raw => {
    const input = sheetShapeCommandInput(raw), target = targetOf(api, input, kind !== 'objects'), shapeId = input.shapeId ?? selectedIds(api, input, target)[0]
    const request: SheetShapeUiRequest = { kind, close: close || input.value === 'close', unitId: target.unitId, sheetId: target.sheetId, expectedRevision: target.revision, expectedHistoryGeneration: target.generation,
      ...(shapeId ? { shapeId } : {}) }
    return requestSheetShapeEditor(api, request)
  }))
  const disposed = api.events.addEvent('WorkbookDisposed', event => clearSheetShapeEditors(api, event.workbookId))
  return { dispose() { registrations.forEach(item => item.dispose()); disposed.dispose(); clearSheetShapeEditors(api) } }
}
