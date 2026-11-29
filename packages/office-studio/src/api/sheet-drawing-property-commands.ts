import type { OfficeStudio } from './office-studio.ts'
import type { Disposable } from './events.ts'
import type { SheetDrawingRef } from '../domain/sheet-drawings.ts'
import { resolveSheetRangeCommandTarget } from './sheet-range-editor-commands.ts'
import { sheetDrawingCommandInput, type SheetDrawingCommandInput } from './sheet-drawing-commands.ts'
import { normalizeSheetDrawingPropertiesPatch, patchSheetDrawingProperties, readSheetDrawingAuthor, type SheetDrawingPropertiesPatch } from '../features/sheet-drawings/sheet-drawing-properties.ts'
import { createSheetDrawingScene, sheetDrawingRefAffectedRanges } from '../features/sheet-drawings/sheet-drawing-host.ts'
import { canViewProtectedRanges } from '../features/sheet-protection/range-protection.ts'
import { getSheetDrawingSelection } from './sheet-drawing-selection.ts'
import { cloneModel } from '../domain/serialization.ts'
import { toExcelWorkbookView } from '../services/excelViewAdapter.ts'
import { assertSheetShapeJson } from '../features/sheet-shapes/sheet-shape-model.ts'

export const SHEET_DRAWING_PROPERTIES_COMMAND = 'sheet.command.update-drawing-properties'
export interface SheetDrawingPropertiesCommandInput extends SheetDrawingCommandInput { properties: SheetDrawingPropertiesPatch }
export function runSheetDrawingPropertiesCommand(api: OfficeStudio, value: SheetDrawingPropertiesCommandInput): boolean {
  if (!value || typeof value !== 'object' || Array.isArray(value) || Object.getOwnPropertySymbols(value).length || ![Object.prototype, null].includes(Object.getPrototypeOf(value))) throw new TypeError('绘图属性命令必须是普通数据对象。')
  const descriptors = Object.getOwnPropertyDescriptors(value)
  if (Object.values(descriptors).some(field => !field.enumerable || !('value' in field))) throw new TypeError('绘图属性命令不接受getter。')
  const { signal, ...dto } = value; assertSheetShapeJson(dto)
  const input = sheetDrawingCommandInput(value), properties = normalizeSheetDrawingPropertiesPatch(value.properties), target = resolveSheetRangeCommandTarget(api, input), revision = api.getWorkbookRevision(target.unitId), generation = api.editor.history.captureSavepoint(target.unitId).generation, userId = api.currentUserId,
    selection = input.selection ?? getSheetDrawingSelection(api, target.unitId, target.sheetId)
  if (!selection.length || !Object.keys(properties).length) return false
  const current = () => {
    if (signal?.aborted) throw new DOMException('绘图属性更新已取消。', 'AbortError')
    if (api.isDisposed || api.currentUserId !== userId || api.getWorkbookModel(target.unitId) !== target.workbook || api.getWorkbookRevision(target.unitId) !== revision || api.editor.history.captureSavepoint(target.unitId).generation !== generation || input.expectedRevision !== undefined && input.expectedRevision !== revision || input.expectedHistoryGeneration !== undefined && input.expectedHistoryGeneration !== generation) throw new Error('绘图属性目标或历史已变化。')
    if (input.host && (input.host.unitId !== target.unitId || input.host.sheetId !== target.sheetId || api.activeWorkbookId !== target.unitId || api.editor.state.activeKind !== 'workbook' || target.workbook.activeSheetId !== target.sheetId)) throw new Error('绘图属性宿主已切换。')
    if (input.expectedSelection && JSON.stringify(input.expectedSelection) !== JSON.stringify(getSheetDrawingSelection(api, target.unitId, target.sheetId))) throw new Error('绘图属性选区已变化。')
    api.assertCanViewWorksheet(target.unitId, target.sheetId); api.assertCanEditWorksheet(target.unitId, target.sheetId)
  }
  current()
  const refs: SheetDrawingRef[] = selection.map(ref => ({ ...ref }))
  for (const ref of refs) if (!readSheetDrawingAuthor(target.workbook, target.sheetId, ref)) throw new Error('绘图对象不存在。')
  const ranges = sheetDrawingRefAffectedRanges(target.workbook, target.sheetId, refs)
  if (!canViewProtectedRanges(target.sheet, ranges, userId)) throw new Error('没有查看绘图完整范围的权限。')
  for (const range of ranges) api.assertCanEditRange(target.unitId, target.sheetId, range)
  const candidate = cloneModel(target.workbook); patchSheetDrawingProperties(candidate, target.sheetId, refs, properties); createSheetDrawingScene(candidate, target.sheetId)
  if (JSON.stringify(candidate) === JSON.stringify(target.workbook)) return false
  current()
  return api.commitWorkbook(target.unitId, '设置绘图属性', model => { current(); patchSheetDrawingProperties(model, target.sheetId, refs, properties) }, { expectedRevision: revision, expectedHistoryGeneration: generation, recalculate: false, preserveStyleInheritance: true, prepareView: model => { toExcelWorkbookView(model) } })
}
export function registerSheetDrawingPropertiesCommand(api: OfficeStudio): Disposable { return api.registerCommand<SheetDrawingPropertiesCommandInput, boolean>(SHEET_DRAWING_PROPERTIES_COMMAND, input => runSheetDrawingPropertiesCommand(api, input)) }
