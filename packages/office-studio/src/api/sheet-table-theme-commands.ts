import type { OfficeStudio } from './office-studio.ts'
import type { Disposable } from './events.ts'
import { workbookCommandGuard, workbookCommandParamsSignature } from './workbook-command-guards.ts'
import { sheetTableCommandTarget } from './sheet-table-filter-commands.ts'
import { SHEET_TABLE_THEME_COMMANDS, prepareSheetTableThemeChange, sheetTableThemeInput } from '../features/sheet-tables/sheet-table-theme.ts'
import { assertSheetClipboardWorkbookChangesEditable } from '../features/sheet-workbench/sheet-clipboard-permissions.ts'
import { compactSheetClipboardRanges } from '../features/sheet-workbench/sheet-clipboard-changes.ts'
import { refreshWorkbookCellStyles } from '../features/sheet-workbench/sheet-style-inheritance.ts'

export function registerSheetTableThemeCommands(api: OfficeStudio): Disposable {
  const registrations = Object.entries(SHEET_TABLE_THEME_COMMANDS).map(([kind, id]) => api.registerCommand<unknown, boolean>(id, raw => {
    const guard = workbookCommandGuard(raw), signature = workbookCommandParamsSignature(raw)
    guard?.()
    const input = sheetTableThemeInput(raw, kind as keyof typeof SHEET_TABLE_THEME_COMMANDS), target = sheetTableCommandTarget(api, input)
    const plan = prepareSheetTableThemeChange(target.model, input, kind as keyof typeof SHEET_TABLE_THEME_COMMANDS)
    refreshWorkbookCellStyles(plan.workbook, undefined, false, api.regionalSettings.region.value)
    const affected = assertSheetClipboardWorkbookChangesEditable(target.model, plan.workbook, api.currentUserId)
    for (const [sheetId, ranges] of Object.entries(plan.affected)) affected[sheetId] = compactSheetClipboardRanges([...(affected[sheetId] ?? []), ...ranges])
    const assertCurrent = () => {
      guard?.(); target.assertCurrent()
      if (workbookCommandParamsSignature(raw) !== signature) throw new Error('表格主题参数或构建器已改变。')
      for (const [sheetId, ranges] of Object.entries(affected)) {
        api.assertCanViewWorksheet(input.unitId, sheetId); api.assertCanEditWorksheet(input.unitId, sheetId)
        for (const range of ranges) { api.assertCanViewRange(input.unitId, sheetId, range); api.assertCanEditRange(input.unitId, sheetId, range) }
      }
    }
    assertCurrent()
    const changed = api.commitWorkbook(input.unitId, kind === 'add' ? '保存并应用表格主题' : '删除自定义表格主题', draft => {
      assertCurrent(); Object.assign(draft, plan.workbook)
    }, { ...target.options, assertCurrent })
    if (changed) {
      const published = api.getWorkbookModel(input.unitId), revision = api.getWorkbookRevision(input.unitId)
      for (const [sheetId, ranges] of Object.entries(affected)) api.publishObserverEvent('SheetValueChanged', () => ({ workbookId: input.unitId, sheetId,
        ranges: ranges.map(range => ({ unitId: input.unitId, sheetId, startRow: range.startRow, endRow: range.endRow, startColumn: range.startCol, endColumn: range.endCol })) }),
      () => api.getWorkbookModel(input.unitId) === published && api.getWorkbookRevision(input.unitId) === revision)
    }
    return changed
  }))
  return { dispose() { registrations.forEach(registration => registration.dispose()) } }
}
