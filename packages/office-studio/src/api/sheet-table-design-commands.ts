import type { OfficeStudio } from './office-studio.ts'
import type { Disposable } from './events.ts'
import { cloneModel } from '../domain/serialization.ts'
import { sheetTableCommandTarget } from './sheet-table-filter-commands.ts'
import { workbookCommandGuard, workbookCommandParamsSignature } from './workbook-command-guards.ts'
import { SHEET_TABLE_DESIGN_COMMAND, planSheetTableDesignCommand, sheetTableDesignInput, sheetTableDesignPrimary } from '../features/sheet-tables/sheet-table-design.ts'
import { requireSheetTable } from '../features/sheet-tables/sheet-table-filter.ts'
import { assertSheetClipboardWorkbookChangesEditable } from '../features/sheet-workbench/sheet-clipboard-permissions.ts'
import { assertSheetRangeChangedValuesValid } from '../features/sheet-workbench/sheet-range-editor-validation.ts'
import { refreshWorkbookCellStyles } from '../features/sheet-workbench/sheet-style-inheritance.ts'

export function registerSheetTableDesignCommands(api: OfficeStudio): Disposable {
  return api.registerCommand<unknown, boolean>(SHEET_TABLE_DESIGN_COMMAND, raw => {
    const guard = workbookCommandGuard(raw), signature = workbookCommandParamsSignature(raw)
    guard?.()
    const input = sheetTableDesignInput(raw), target = sheetTableCommandTarget(api, input)
    const before = api.getSelectionState(input.unitId, target.table.sheetId), selectionSignature = workbookCommandParamsSignature(before)
    const current = () => {
      guard?.(); target.assertCurrent()
      if (signature !== workbookCommandParamsSignature(raw) || selectionSignature !== workbookCommandParamsSignature(api.getSelectionState(input.unitId, target.table.sheetId))) throw new Error('表格设计参数或选区已改变。')
    }
    current()
    const plan = planSheetTableDesignCommand(target.model, input, api.currentUserId, api.regionalSettings.region.value)
    refreshWorkbookCellStyles(plan.workbook, undefined, false, api.regionalSettings.region.value)
    for (const sheet of target.model.sheets) assertSheetRangeChangedValuesValid(sheet, plan.workbook, sheet.id,
      { userId: api.currentUserId, region: api.regionalSettings.region.value })
    const affected = assertSheetClipboardWorkbookChangesEditable(target.model, plan.workbook, api.currentUserId)
    const assertFinal = () => {
      current()
      for (const [sheetId, ranges] of Object.entries(affected)) {
        api.assertCanViewWorksheet(input.unitId, sheetId); api.assertCanEditWorksheet(input.unitId, sheetId)
        for (const range of ranges) { api.assertCanViewRange(input.unitId, sheetId, range); api.assertCanEditRange(input.unitId, sheetId, range) }
      }
    }
    const after = before && cloneModel(before), table = requireSheetTable(plan.workbook, input.tableId)
    if (after?.primary && after.ranges.length === 1) {
      const primary = sheetTableDesignPrimary(target.table, table, after.primary)
      if (primary.row !== after.primary.row || primary.column !== after.primary.column) {
        after.primary = primary; after.activeRangeIndex = 0; after.ranges = [{ unitId: input.unitId, sheetId: table.sheetId,
          startRow: primary.row, endRow: primary.row, startColumn: primary.column, endColumn: primary.column, rangeType: 0 }]
      }
    }
    assertFinal()
    const changed = api.commitWorkbook(input.unitId, '更新表格设计', draft => { assertFinal(); Object.assign(draft, plan.workbook) },
      { ...target.options, assertCurrent: assertFinal, ...(before && after ? { selections: { sheetId: table.sheetId, before, after } } : {}) })
    if (changed) {
      const published = api.getWorkbookModel(input.unitId), revision = api.getWorkbookRevision(input.unitId)
      const publishedCurrent = () => api.getWorkbookModel(input.unitId) === published && api.getWorkbookRevision(input.unitId) === revision
      if (plan.edits.length) api.publishObserverEvent('SheetStructureChanged', () => ({ workbookId: input.unitId, sheetId: table.sheetId, edits: cloneModel(plan.edits) }), publishedCurrent)
      for (const [sheetId, ranges] of Object.entries(affected)) api.publishObserverEvent('SheetValueChanged', () => ({ workbookId: input.unitId, sheetId,
        ranges: ranges.map(range => ({ unitId: input.unitId, sheetId, startRow: range.startRow, endRow: range.endRow, startColumn: range.startCol, endColumn: range.endCol })) }), publishedCurrent)
    }
    return changed
  })
}
