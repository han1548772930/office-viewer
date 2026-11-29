import type { OfficeStudio } from './office-studio.ts'
import type { Disposable } from './events.ts'
import { toExcelWorkbookView } from '../services/excelViewAdapter.ts'
import { cloneModel } from '../domain/serialization.ts'
import { workbookCommandGuard, workbookCommandParamsSignature } from './workbook-command-guards.ts'
import { requestSheetPrintAction, refreshSheetPrintRuntimeEditors, updateSheetPrintRuntimeSettings } from './sheet-print-editors.ts'
import { SHEET_PRINT_COMMANDS, sheetPrintCommandInput, sheetPrintSettingsForCommand, type SheetPrintAction } from '../features/sheet-print/sheet-print-commands.ts'
import { resetWorkbookPrintSettings } from '../features/sheet-print/sheet-print-resources.ts'

export function registerSheetPrintCommands(api: OfficeStudio): Disposable {
  const registrations = Object.entries(SHEET_PRINT_COMMANDS).map(([action, id]) => api.registerCommand<unknown, boolean | Promise<boolean>>(id, raw => {
    const input = sheetPrintCommandInput(raw), signature = workbookCommandParamsSignature(raw), guard = workbookCommandGuard(raw), model = api.getWorkbookModel(input.unitId)
    guard?.()
    if (!model) throw new Error('打印工作簿已经关闭。')
    if (action === 'cancel' || action === 'closeGrid') return requestSheetPrintAction(api, input.unitId, action, input)
    if (action === 'screenshot') return requestSheetPrintAction(api, input.unitId, action, input)
    const revision = api.getWorkbookRevision(input.unitId), generation = api.editor.history.captureSavepoint(input.unitId).generation, userId = api.currentUserId,
      outputGeneration = api.getWorkbookOutputPermissionGeneration(input.unitId), sheetId = input.sheetId ?? model.activeSheetId
    const assertCurrent = () => {
      guard?.()
      if (api.isDisposed || api.getWorkbookModel(input.unitId) !== model || api.currentUserId !== userId || api.getWorkbookRevision(input.unitId) !== revision
        || api.editor.history.captureSavepoint(input.unitId).generation !== generation || workbookCommandParamsSignature(raw) !== signature
        || api.getWorkbookOutputPermissionGeneration(input.unitId) !== outputGeneration
        || input.expectedRevision !== undefined && input.expectedRevision !== revision
        || input.expectedHistoryGeneration !== undefined && input.expectedHistoryGeneration !== generation || input.expectedUserId !== undefined && input.expectedUserId !== userId
        || input.host && (input.host.unitId !== input.unitId || input.host.sheetId !== sheetId || api.activeWorkbookId !== input.unitId || api.editor.state.activeKind !== 'workbook' || model.activeSheetId !== sheetId)) throw new Error('打印来源、参数、用户、权限或编辑器宿主已经改变。')
    }
    assertCurrent()
    if (action === 'set') {
      for (const sheet of model.sheets) { api.assertCanViewWorksheet(input.unitId, sheet.id); api.assertCanEditWorksheet(input.unitId, sheet.id) }
      const settings = sheetPrintSettingsForCommand(model.printSettings, input)
      const changed = api.commitWorkbook(input.unitId, '设置打印页面', draft => {
        assertCurrent(); if (settings) draft.printSettings = cloneModel(settings); else resetWorkbookPrintSettings(draft)
      }, { expectedRevision: revision, expectedHistoryGeneration: generation, assertCurrent, recalculate: false, preserveStyleInheritance: true, prepareView: toExcelWorkbookView })
      if (changed) {
        const published = api.getWorkbookModel(input.unitId), nextRevision = api.getWorkbookRevision(input.unitId)
        api.publishObserverEvent('SheetPrintSettingsChanged', () => ({ workbookId: input.unitId, settings: settings ? cloneModel(settings) : null }),
          () => api.getWorkbookModel(input.unitId) === published && api.getWorkbookRevision(input.unitId) === nextRevision)
      }
      return changed
    }
    // The host checks the exact resolved print ranges, titles, drawings and chart
    // sources before media preparation and again before browser output.
    if (!api.getWorkbookOutputPermissions(input.unitId).print) throw new Error('当前用户没有工作簿打印权限。')
    if (sheetId) api.assertCanViewWorksheet(input.unitId, sheetId)
    if (action === 'updateLayout' || action === 'updateRender' || action === 'preview') {
      if (action === 'preview' ? !input.settings : input.settings !== undefined || action === 'updateLayout' && input.renderConfig !== undefined || action === 'updateRender' && input.layoutConfig !== undefined) throw new Error('临时打印配置类型不匹配。')
      assertCurrent(); updateSheetPrintRuntimeSettings(api, input.unitId, input)
      // An unmounted workbook can be configured through the public facade.
      // A mounted host immediately refreshes its independent preview job.
      refreshSheetPrintRuntimeEditors(api, input.unitId, { ...input, sheetId }); return true
    }
    return requestSheetPrintAction(api, input.unitId, action as SheetPrintAction, { ...input, sheetId,
      expectedRevision: revision, expectedHistoryGeneration: generation, expectedUserId: userId })
  }))
  return { dispose() { registrations.forEach(registration => registration.dispose()) } }
}
