import type { OfficeStudio } from './office-studio.ts'
import type { Disposable } from './events.ts'
import { cloneModel } from '../domain/serialization.ts'
import { toExcelWorkbookView } from '../services/excelViewAdapter.ts'
import { workbookCommandGuard, workbookCommandParamsSignature } from './workbook-command-guards.ts'
import { requestSheetWatermarkEditor } from './sheet-watermark-editors.ts'
import { SHEET_WATERMARK_COMMANDS, sheetWatermarkCommandInput, type SheetWatermarkSetInput } from '../features/sheet-watermark/sheet-watermark-commands.ts'

export function registerSheetWatermarkCommands(api: OfficeStudio): Disposable {
  const registrations = Object.entries(SHEET_WATERMARK_COMMANDS).map(([action, id]) => api.registerCommand<unknown, boolean>(id, raw => {
    const input = sheetWatermarkCommandInput(raw, action === 'set'), signature = workbookCommandParamsSignature(raw), guard = workbookCommandGuard(raw)
    guard?.()
    const model = api.getWorkbookModel(input.unitId)
    if (!model) throw new Error('水印工作簿已经关闭。')
    const sheetId = input.sheetId ?? input.subUnitId ?? model.activeSheetId
    if (!model.sheets.some(sheet => sheet.id === sheetId)) throw new Error('水印工作表已经关闭。')
    const revision = api.getWorkbookRevision(input.unitId), generation = api.editor.history.captureSavepoint(input.unitId).generation, userId = api.currentUserId
    const sourceSignature = JSON.stringify(model.watermark)
    const assertCurrent = () => {
      sheetWatermarkCommandInput(raw, action === 'set')
      guard?.()
      if (api.isDisposed || api.getWorkbookModel(input.unitId) !== model || api.getWorkbookRevision(input.unitId) !== revision
        || api.editor.history.captureSavepoint(input.unitId).generation !== generation || api.currentUserId !== userId
        || JSON.stringify(model.watermark) !== sourceSignature || workbookCommandParamsSignature(raw) !== signature
        || input.expectedRevision !== undefined && input.expectedRevision !== revision
        || input.expectedHistoryGeneration !== undefined && input.expectedHistoryGeneration !== generation
        || input.expectedUserId !== undefined && input.expectedUserId !== userId) throw new Error('水印、参数、用户或内容版本已改变，请重新打开编辑器。')
      if (input.host && (input.host.unitId !== input.unitId || input.host.sheetId !== sheetId || api.activeWorkbookId !== input.unitId
        || api.editor.state.activeKind !== 'workbook' || model.activeSheetId !== sheetId)) throw new Error('水印编辑器宿主已经切换。')
      // The watermark belongs to this workbook and overlays every worksheet.
      // It does not read or modify individual cell contents or range styles.
      for (const sheet of model.sheets) { api.assertCanViewWorksheet(input.unitId, sheet.id); api.assertCanEditWorksheet(input.unitId, sheet.id) }
    }
    assertCurrent()
    if (action === 'open') return requestSheetWatermarkEditor(api, input.unitId, { ...input, sheetId, expectedRevision: revision,
      expectedHistoryGeneration: generation, expectedUserId: userId })
    const watermark = action === 'set' ? cloneModel((input as SheetWatermarkSetInput).watermark) : undefined
    const changed = api.commitWorkbook(input.unitId, action === 'set' ? '设置水印' : '删除水印', draft => {
      assertCurrent()
      if (watermark === undefined) delete draft.watermark
      else draft.watermark = cloneModel(watermark)
    }, { expectedRevision: revision, expectedHistoryGeneration: generation, assertCurrent, recalculate: false,
      preserveStyleInheritance: true, prepareView: toExcelWorkbookView })
    if (changed) {
      const published = api.getWorkbookModel(input.unitId), publishedRevision = api.getWorkbookRevision(input.unitId)
      api.publishObserverEvent('SheetWatermarkChanged', () => ({ scope: 'workbook', unitId: input.unitId, watermark: watermark === undefined ? null : cloneModel(watermark) }),
        () => api.getWorkbookModel(input.unitId) === published && api.getWorkbookRevision(input.unitId) === publishedRevision)
    }
    return changed
  }))
  return { dispose() { registrations.forEach(registration => registration.dispose()) } }
}
