import type { OfficeStudio } from './office-studio.ts'
import type { ApiSheetSelection, Disposable } from './events.ts'
import { cloneModel } from '../domain/serialization.ts'
import { toExcelWorkbookView } from '../services/excelViewAdapter.ts'
import { COMMIT_SHEET_CELL_INPUT_COMMAND, sheetCellInputCommandInput,
  type SheetCellInputCommandResult } from '../features/sheet-workbench/sheet-cell-input-command.ts'
import { planSheetCellInputTransaction, resolveSheetCellInputNavigationSelection } from '../features/sheet-workbench/sheet-cell-input-transaction.ts'
import type { WorkbookModel } from '../domain/model.ts'
import { sheetClipboardChangedValueRanges } from '../features/sheet-workbench/sheet-clipboard-changes.ts'
import { bindWorkbookCommandGuard, workbookCommandGuard, workbookCommandParamsSignature } from './workbook-command-guards.ts'
import { SET_SHEET_SELECTIONS_OPERATION } from './sheet-selection-commands.ts'
import { prepareSheetExternalFormulaInput } from './sheet-formula-external-references.ts'

function navigationSelection(workbook: WorkbookModel, unitId: string, sheetId: string, point: { row: number; column: number }): ApiSheetSelection {
  const state = resolveSheetCellInputNavigationSelection(workbook, sheetId, point)
  return { ranges: state.ranges.map(range => ({ unitId, sheetId, startRow: range.startRow, endRow: range.endRow,
    startColumn: range.startCol, endColumn: range.endCol, ...(range.rangeType === undefined ? {} : { rangeType: range.rangeType }) })),
  activeRangeIndex: state.activeRangeIndex, ...(state.primary ? { primary: { ...state.primary } } : {}) }
}

export function registerSheetCellInputCommands(api: OfficeStudio): Disposable {
  return api.registerCommand<unknown, SheetCellInputCommandResult>(COMMIT_SHEET_CELL_INPUT_COMMAND, params => {
    const guard = workbookCommandGuard(params), signature = workbookCommandParamsSignature(params)
    guard?.()
    const input = sheetCellInputCommandInput(params), workbook = api.getWorkbookModel(input.unitId)
    if (!workbook) throw new Error('找不到输入的目标工作簿。')
    const revision = api.getWorkbookRevision(input.unitId), userId = api.currentUserId
    const history = api.editor.history.captureSavepoint(input.unitId)
    const historyOwner = api.editor.history.units[input.unitId], selection = api.getSelectionState(input.unitId, input.sheetId)
    const selectionSignature = workbookCommandParamsSignature(selection)
    const assertCurrent = (): void => {
      guard?.()
      if (api.getWorkbookModel(input.unitId) !== workbook || api.getWorkbookRevision(input.unitId) !== revision
        || api.currentUserId !== userId || api.editor.history.units[input.unitId] !== historyOwner
        || api.editor.history.captureSavepoint(input.unitId).generation !== history.generation
        || workbookCommandParamsSignature(params) !== signature
        || (input.navigation || input.arrayRange && input.session) && workbookCommandParamsSignature(api.getSelectionState(input.unitId, input.sheetId)) !== selectionSignature) {
        throw new Error('输入目标、选区、用户或内容版本已更改，草稿已保留。')
      }
    }
    assertCurrent()
    api.assertCanViewWorksheet(input.unitId, input.sheetId)
    const external = prepareSheetExternalFormulaInput(api, params, input, workbook)
    const plan = planSheetCellInputTransaction(workbook, input, { region: api.regionalSettings.region.value,
      currentYear: new Date().getFullYear(), userId, nativeEditableRangeAccess: api.nativeEditableRangeAccess(input.unitId) }, selection, external)
    if (!plan.result.accepted) return cloneModel(plan.result)
    const assertPlanCurrent = (): void => {
      assertCurrent()
      external?.assertCurrent()
      for (const [sheetId, ranges] of Object.entries(plan.affected)) {
        api.assertCanViewWorksheet(input.unitId, sheetId); api.assertCanEditWorksheet(input.unitId, sheetId)
        for (const range of ranges) { api.assertCanViewRange(input.unitId, sheetId, range); api.assertCanEditRange(input.unitId, sheetId, range) }
      }
    }
    assertPlanCurrent()
    // Content publication resolves this requested cell against the fully
    // recalculated model. Early normalization can select a different cell if
    // the edited value changes a filter during that same commit.
    const after: ApiSheetSelection | undefined = plan.navigation ? { ranges: [{ unitId: input.unitId, sheetId: input.sheetId,
      startRow: plan.navigation.row, endRow: plan.navigation.row, startColumn: plan.navigation.column, endColumn: plan.navigation.column,
      rangeType: 0 }], activeRangeIndex: 0, primary: { ...plan.navigation } } : undefined
    let changed = false
    if (plan.result.changed) changed = api.commitWorkbookCandidate(input.unitId, input.arrayRange ? '固定数组公式' : '编辑单元格', plan.workbook,
    { expectedRevision: revision, expectedHistoryGeneration: history.generation, assertCurrent: assertPlanCurrent,
      preserveStyleInheritance: true, prepareView: model => { toExcelWorkbookView(model) },
      ...(selection && after ? { selections: { sheetId: input.sheetId, before: selection, after } } : {}) })
    else if (after) {
      // Selection-only navigation has no content-history entry. Its extension
      // hooks must retain the original editor target as well.
      api.executeCommandSync(SET_SHEET_SELECTIONS_OPERATION, bindWorkbookCommandGuard({ unitId: input.unitId, sheetId: input.sheetId,
        ranges: after.ranges, options: after }, assertPlanCurrent))
    }
    const published = api.getWorkbookModel(input.unitId), publishedRevision = api.getWorkbookRevision(input.unitId)
    const current = () => api.getWorkbookModel(input.unitId) === published && api.getWorkbookRevision(input.unitId) === publishedRevision
      && publishedRevision === revision + Number(changed) && api.currentUserId === userId
      && api.editor.history.units[input.unitId] === historyOwner
    if (changed) {
      if (plan.edit) api.publishObserverEvent('SheetStructureChanged', () => ({ workbookId: input.unitId, sheetId: input.sheetId,
        edits: [cloneModel(plan.edit!)] }), current)
      for (const sheet of plan.workbook.sheets) {
        const before = workbook.sheets.find(value => value.id === sheet.id)!, ranges = sheetClipboardChangedValueRanges(before, sheet)
        if (ranges.length) api.publishObserverEvent('SheetValueChanged', () => ({ workbookId: input.unitId, sheetId: sheet.id,
          ranges: ranges.map(range => ({ unitId: input.unitId, sheetId: sheet.id, startRow: range.startRow, endRow: range.endRow,
            startColumn: range.startCol, endColumn: range.endCol })) }), current)
      }
    }
    const finalSelection = after && current() ? api.getSelectionState(input.unitId, input.sheetId) : undefined
    const expected = plan.navigation && published && current() ? navigationSelection(published, input.unitId, input.sheetId, plan.navigation) : undefined
    const selected = expected && current() && finalSelection && workbookCommandParamsSignature(finalSelection) === workbookCommandParamsSignature(expected)
    return { ...cloneModel(plan.result), changed, ...(selected && finalSelection?.primary ? { selection: { ...finalSelection.primary } } : {}) }
  })
}
