import type { OfficeStudio } from './office-studio.ts'
import type { Disposable } from './events.ts'
import { cloneModel } from '../domain/serialization.ts'
import { workbookCommandGuard, workbookCommandParamsSignature } from './workbook-command-guards.ts'
import { sheetTableCommandTarget } from './sheet-table-filter-commands.ts'
import { SHEET_TABLE_CONVERT_COMMAND, SheetTableConvertError, prepareSheetTableConvertStyles, sheetTableConvertInput, sheetTableConvertOptions } from '../features/sheet-tables/sheet-table-convert.ts'
import { convertWorkbookTableReferencesToRanges } from '../features/sheet-workbench/sheet-table-convert-resources.ts'
import { assertSheetClipboardWorkbookChangesEditable } from '../features/sheet-workbench/sheet-clipboard-permissions.ts'
import { assertSheetRangeChangedValuesValid } from '../features/sheet-workbench/sheet-range-editor-validation.ts'
import { compactSheetClipboardRanges } from '../features/sheet-workbench/sheet-clipboard-changes.ts'
import { refreshWorkbookCellStyles } from '../features/sheet-workbench/sheet-style-inheritance.ts'

export function registerSheetTableConvertCommands(api: OfficeStudio): Disposable {
  return api.registerCommand<unknown, Promise<boolean>>(SHEET_TABLE_CONVERT_COMMAND, async raw => {
    const guard = workbookCommandGuard(raw), signature = workbookCommandParamsSignature(raw), context = sheetTableConvertOptions(raw)
    guard?.()
    const input = sheetTableConvertInput(raw), target = sheetTableCommandTarget(api, input)
    const selection = api.getSelectionState(input.unitId, target.table.sheetId), selectedSignature = workbookCommandParamsSignature(selection), startedAt = performance.now()
    const assertCurrent = () => {
      guard?.(); context?.assertCurrent?.(); target.assertCurrent()
      if (signature !== workbookCommandParamsSignature(raw) || sheetTableConvertOptions(raw) !== context) throw new Error('表格转换参数或任务已改变。')
      if (selectedSignature !== workbookCommandParamsSignature(api.getSelectionState(input.unitId, target.table.sheetId))) throw new Error('表格转换选区已改变，请重新打开转换。')
      if (context?.signal?.aborted) throw new SheetTableConvertError('TABLE_CONVERT_CANCELLED', '已取消表格转换，原表格保持不变。')
      if (performance.now() - startedAt > (input.timeoutMs ?? 30_000)) throw new SheetTableConvertError('TABLE_CONVERT_TIMEOUT', '表格转换超时，原表格保持不变。')
    }
    assertCurrent()
    const plan = await prepareSheetTableConvertStyles(target.model, { ...input, expectedRevision: target.revision }, { ...context, assertCurrent })
    assertCurrent()
    try { context?.onProgress?.({ requestId: plan.metrics.requestId, documentId: input.unitId, baseRevision: target.revision, kind: 'tableConvert',
      phase: 'references', processed: 0, total: plan.metrics.cellCount }) } catch { /* Progress is observational. */ }
    // Give queued input/cancel messages a real event-loop turn before the
    // current synchronous shared reference pass and again before publication.
    await new Promise<void>(resolve => globalThis.setTimeout(resolve, 0))
    assertCurrent()
    convertWorkbookTableReferencesToRanges(plan.workbook, target.model, input.tableId)
    refreshWorkbookCellStyles(plan.workbook, undefined, false, api.regionalSettings.region.value)
    for (const before of target.model.sheets) assertSheetRangeChangedValuesValid(before, plan.workbook, before.id,
      { userId: api.currentUserId, region: api.regionalSettings.region.value })
    const affected = assertSheetClipboardWorkbookChangesEditable(target.model, plan.workbook, api.currentUserId)
    affected[plan.sheetId] = compactSheetClipboardRanges([...(affected[plan.sheetId] ?? []), plan.range])
    const assertFinal = () => {
      assertCurrent()
      for (const [sheetId, ranges] of Object.entries(affected)) {
        api.assertCanViewWorksheet(input.unitId, sheetId); api.assertCanEditWorksheet(input.unitId, sheetId)
        for (const range of ranges) { api.assertCanViewRange(input.unitId, sheetId, range); api.assertCanEditRange(input.unitId, sheetId, range) }
      }
    }
    await new Promise<void>(resolve => globalThis.setTimeout(resolve, 0))
    assertFinal()
    const changed = api.commitWorkbook(input.unitId, '将表格转换为普通区域', draft => { assertFinal(); Object.assign(draft, plan.workbook) },
      { ...target.options, assertCurrent: assertFinal, ...(selection ? { selections: { sheetId: target.table.sheetId, before: cloneModel(selection), after: cloneModel(selection) } } : {}) })
    if (changed) {
      const published = api.getWorkbookModel(input.unitId), revision = api.getWorkbookRevision(input.unitId)
      for (const [sheetId, ranges] of Object.entries(affected)) api.publishObserverEvent('SheetValueChanged', () => ({ workbookId: input.unitId, sheetId,
        ranges: ranges.map(range => ({ unitId: input.unitId, sheetId, startRow: range.startRow, endRow: range.endRow, startColumn: range.startCol, endColumn: range.endCol })) }),
      () => api.getWorkbookModel(input.unitId) === published && api.getWorkbookRevision(input.unitId) === revision)
    }
    return changed
  }, { asynchronous: true })
}
