import type { OfficeStudio } from './office-studio'
import type { SpreadsheetSheet } from '../domain/model'
import type { SheetDataQueryAccess } from '../features/sheet-workbench/sheet-data-region'

/** Bind synchronous reads to one workbook owner, history and permission context. */
export function sheetDataQuery(api: OfficeStudio, unitId: string, sheetId: string): {
  sheet: SpreadsheetSheet; access: SheetDataQueryAccess
} {
  const workbook = api.getWorkbookModel(unitId)
  if (!workbook) throw new Error(`Workbook not found: ${unitId}`)
  const sheet = workbook.sheets.find(candidate => candidate.id === sheetId)
  if (!sheet) throw new Error(`Worksheet not found: ${sheetId}`)
  const revision = api.getWorkbookRevision(unitId), savepoint = api.editor.history.captureSavepoint(unitId),
    history = api.editor.history.units[unitId], userId = api.currentUserId
  const assertCurrent = () => {
    const currentSavepoint = api.editor.history.captureSavepoint(unitId)
    if (api.isDisposed || api.getWorkbookModel(unitId) !== workbook || workbook.sheets.find(candidate => candidate.id === sheetId) !== sheet
      || api.getWorkbookRevision(unitId) !== revision || api.currentUserId !== userId || api.editor.history.units[unitId] !== history
      || currentSavepoint.generation !== savepoint.generation || currentSavepoint.revision !== savepoint.revision) {
      throw new Error('工作簿、历史或权限已更改，请重新查询。')
    }
  }
  assertCurrent()
  api.assertCanViewWorksheet(unitId, sheetId)
  assertCurrent()
  return { sheet, access: { assertCurrent, assertReadable: range => api.assertCanViewRange(unitId, sheetId, range) } }
}
