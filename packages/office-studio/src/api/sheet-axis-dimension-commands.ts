import { SheetAxes } from '../domain/sheet-axis-structure.ts'
import type { OfficeStudio } from './office-studio.ts'
import type { Disposable } from './events.ts'
import { toExcelWorkbookView } from '../services/excelViewAdapter.ts'
import { resolveSheetRangeCommandTarget } from './sheet-range-editor-commands.ts'
import { applySheetAxisDimensionCommand, SHEET_AXIS_DIMENSION_COMMAND_IDS, sheetAxisDimensionActionForCommand,
  sheetAxisDimensionCommandInput, sheetAxisDimensionTargetRanges } from '../features/sheet-workbench/sheet-axis-dimensions.ts'
import { createSheetValidationTagOptionsResolver } from '../features/sheet-validation/validation-cell-options.ts'
import { assertSheetAxisCommandOwner } from '../features/sheet-workbench/sheet-axis-gesture.ts'

export function registerSheetAxisDimensionCommands(api: OfficeStudio): Disposable {
  const registrations = SHEET_AXIS_DIMENSION_COMMAND_IDS.map(id => api.registerCommand<unknown, boolean>(id, params => {
    const input = sheetAxisDimensionCommandInput(params), action = sheetAxisDimensionActionForCommand(id)
    if (!action) return false
    const target = resolveSheetRangeCommandTarget(api, input)
    const revision = api.getWorkbookRevision(target.unitId), generation = api.editor.history.captureSavepoint(target.unitId).generation, userId = api.currentUserId
    const assertCurrent = () => {
      assertSheetAxisCommandOwner(input, { expectedRevision: api.getWorkbookRevision(target.unitId),
        expectedHistoryGeneration: api.editor.history.captureSavepoint(target.unitId).generation, expectedUserId: api.currentUserId })
      if (api.isDisposed || api.getWorkbookRevision(target.unitId) !== revision || api.editor.history.captureSavepoint(target.unitId).generation !== generation
        || api.currentUserId !== userId || input.host === 'workbench' && (api.activeWorkbookId !== target.unitId
          || api.editor.state.activeKind !== 'workbook' || api.getWorkbookModel(target.unitId)?.activeSheetId !== target.sheetId)) throw new Error('行列操作目标已更改。')
      api.assertCanViewWorksheet(target.unitId, target.sheetId)
      api.assertCanEditWorksheet(target.unitId, target.sheetId)
    }
    assertCurrent()
    const anchor = input.index ?? (action.axis === SheetAxes.Row ? input.anchorRow : input.anchorCol)
    const ranges = sheetAxisDimensionTargetRanges(target.sheet, action.axis, target.ranges, anchor)
    if (!ranges.length) return false
    const changed = api.commitWorkbook(target.unitId, action.axis === SheetAxes.Row ? action.kind === 'auto' ? '自动行高' : '设置行高'
      : action.kind === 'auto' ? '自动列宽' : '设置列宽', model => {
      assertCurrent()
      const sheet = model.sheets.find(item => item.id === target.sheetId)!
      const region = api.regionalSettings.region.value
      applySheetAxisDimensionCommand(sheet, ranges, action, input,
        api.currentUserId, { measure: api.sheetTextMeasure, region, styleContext: model, userId: api.currentUserId,
          validationTagOptions: createSheetValidationTagOptionsResolver(model, sheet.id, api.currentUserId, region) }, model.date1904)
    }, { recalculate: false, expectedRevision: revision, expectedHistoryGeneration: generation, assertCurrent,
      prepareView: model => { assertCurrent(); toExcelWorkbookView(model); assertCurrent() } })
    if (changed) api.publishObserverEvent('SheetDimensionsChanged', () => ({ workbookId: target.unitId, sheetId: target.sheetId,
      axis: action.axis, automatic: action.kind === 'auto', ranges: ranges.map(range => ({ startRow: range.startRow, endRow: range.endRow,
        startColumn: range.startCol, endColumn: range.endCol, unitId: target.unitId, sheetId: target.sheetId })) }))
    return changed
  }))
  return { dispose: () => registrations.forEach(registration => registration.dispose()) }
}
