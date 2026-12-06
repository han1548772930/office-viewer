import type { OfficeStudio } from './office-studio.ts'
import type { OfficeComputeClient } from '../compute/client.ts'
import { ComputeError } from '../compute/errors.ts'
import { cloneModel } from '../domain/serialization.ts'
import type { WorkbookModel } from '../domain/model.ts'
import { yieldFormulaHost } from '../compute/formula-workbook-codec.ts'
import { toExcelWorkbookView } from '../services/excelViewAdapter.ts'
import { fontFormatActionForCommand, sheetFontFormatCommandInput, sheetFontFormatInputRanges } from '../features/sheet-workbench/sheet-font-format-command.ts'
import { layoutFormatActionForCommand } from '../features/sheet-workbench/sheet-layout-format-command.ts'
import { numberFormatActionForCommand, sheetNumberFormatActionRanges } from '../features/sheet-workbench/sheet-number-format-command.ts'
import { planSheetRangeInWorker, sheetRangeAsyncOptions } from '../features/sheet-workbench/sheet-range-worker-plan.ts'
import { sheetFormatTaskLabel, sheetFormatTaskWork, type SheetFormatTaskRequest } from '../features/sheet-workbench/sheet-format-task.ts'
import { SHEET_TEXT_TO_NUMBER_COMMAND } from '../features/sheet-workbench/sheet-text-to-number-command.ts'
import { OfficeCommandDisabledError } from '../platform/commands/command-availability.ts'

/** Font/layout/number menus, aliases and Facade helpers prepare the same
 * detached Worker candidate, then publish through the ordinary content history. */
export async function executeSheetFormatAsync(api: OfficeStudio, compute: OfficeComputeClient, id: string, raw: unknown): Promise<boolean> {
  const input = sheetFontFormatCommandInput(raw), options = sheetRangeAsyncOptions(input as unknown as Record<string, unknown>)
  const unitId = input.unitId ?? api.activeWorkbookId, workbook = api.getWorkbookModel(unitId)
  if (!workbook) throw new Error(`Workbook not found: ${unitId}`)
  const selected = api.getSelection(), sheetId = input.sheetId ?? input.subUnitId ?? (selected?.unitId === unitId ? selected.sheetId : undefined) ?? workbook.activeSheetId
  if (input.sheetId !== undefined && input.subUnitId !== undefined && input.sheetId !== input.subUnitId) throw new TypeError('格式工作表标识不一致。')
  const explicitRanges = sheetFontFormatInputRanges(input), ranges = cloneModel(explicitRanges ?? (selected?.unitId === unitId && selected.sheetId === sheetId
    ? api.getSelections().map(range => ({ startRow: range.startRow, endRow: range.endRow, startCol: range.startColumn, endCol: range.endColumn })) : []))
  const selectedPrimary = !explicitRanges && selected?.unitId === unitId && selected.sheetId === sheetId ? api.getSelectionState()?.primary : undefined
  const primary = input.primary !== undefined ? input.primary : selectedPrimary ? { row: selectedPrimary.row, col: selectedPrimary.column } : undefined
  if (primary !== undefined && (primary === null || typeof primary !== 'object')) throw new TypeError('格式的主单元格无效。')
  if (input.host !== undefined && (!input.host || typeof input.host.unitId !== 'string' || typeof input.host.sheetId !== 'string')) throw new TypeError('格式宿主标识无效。')
  const font = fontFormatActionForCommand(id, input), layout = font ? undefined : layoutFormatActionForCommand(id, input)
  const number = font || layout ? undefined : numberFormatActionForCommand(id, raw, api.regionalSettings.region.value)
  const request: SheetFormatTaskRequest | undefined = id === SHEET_TEXT_TO_NUMBER_COMMAND ? { operation: 'textToNumber', sheetId, ranges }
    : font ? { operation: 'font', sheetId, ranges, action: cloneModel(font), ...(primary ? { primary: { ...primary } } : {}) }
    : layout ? { operation: 'layout', sheetId, ranges, action: cloneModel(layout), ...(primary ? { primary: { ...primary } } : {}) }
      : number ? { operation: 'numberFormat', sheetId, ranges, action: cloneModel(number) } : undefined
  if (!request) return false
  const scope = request.operation === 'numberFormat' ? sheetNumberFormatActionRanges(ranges, request.action) : ranges
  if (!scope.length) return false
  const revision = api.getWorkbookRevision(unitId), history = api.editor.history.captureSavepoint(unitId).generation
  for (const [value, actual] of [[input.expectedRevision, revision], [input.expectedHistoryGeneration, history]]) {
    if (value !== undefined && (!Number.isSafeInteger(value) || value !== actual)) throw new ComputeError('COMPUTE_STALE_RESULT', '格式请求的内容或历史已更改')
  }
  const userId = api.currentUserId, region = api.regionalSettings.region.value, navigation = api.workbenchNavigationGeneration
  const host = input.host && { ...input.host }
  const assertCurrent = () => {
    if (options.signal?.aborted) throw new ComputeError('COMPUTE_CANCELLED', '格式操作已取消')
    if (api.isDisposed || api.getWorkbookModel(unitId) !== workbook || api.getWorkbookRevision(unitId) !== revision
      || api.editor.history.captureSavepoint(unitId).generation !== history || api.currentUserId !== userId || api.regionalSettings.region.value !== region
      || host && (host.unitId !== unitId || host.sheetId !== sheetId || api.activeWorkbookId !== unitId || api.editor.state.activeKind !== 'workbook'
        || api.getWorkbookModel(unitId)?.activeSheetId !== sheetId || api.workbenchNavigationGeneration !== navigation)) throw new ComputeError('COMPUTE_STALE_RESULT', '格式的内容、历史、用户、区域或宿主已更改')
    for (const command of [id, `${id}-async`]) {
      const reasons = api.getCommandDisabledReasons(command, unitId)
      if (reasons.length) throw new OfficeCommandDisabledError(command, reasons)
    }
    api.assertCanViewWorksheet(unitId, sheetId); api.assertCanEditWorksheet(unitId, sheetId)
  }
  const assertScope = async () => {
    assertCurrent()
    for (let index = 0; index < scope.length; index++) {
      api.assertCanViewRange(unitId, sheetId, scope[index]!); api.assertCanEditRange(unitId, sheetId, scope[index]!)
      if (index % 512 === 511) { await yieldFormulaHost(); assertCurrent() }
    }
  }
  await assertScope()
  const sheet = workbook.sheets.find(value => value.id === sheetId)
  if (!sheet) throw new ComputeError('COMPUTE_STALE_RESULT', '格式工作表已移除')
  const outcome = await planSheetRangeInWorker(workbook, request, { ...options, compute, revision, userId, region, assertCurrent,
    ...sheetFormatTaskWork(request, Object.keys(sheet.cells).length) })
  assertCurrent()
  if (!outcome.details[request.operation]?.changed) return false
  const next = outcome.workbook.sheets.find(value => value.id === sheetId)
  if (!next || outcome.workbook.sheets.length !== workbook.sheets.length || outcome.workbook.sheets.some(value => !workbook.sheets.some(original => original.id === value.id))) {
    throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '格式结果的工作表结构无效')
  }
  await assertScope(); assertCurrent()
  const commitOptions = { expectedRevision: revision, expectedHistoryGeneration: history, assertCurrent, preserveStyleInheritance: true,
    signal: options.signal, timeoutMs: options.timeoutMs, onFormulaProgress: options.onProgress, onPivotProgress: options.onProgress,
    prepareView: (model: WorkbookModel) => { toExcelWorkbookView(model) } }
  const apply = (model: WorkbookModel) => {
    assertCurrent()
    const index = model.sheets.findIndex(value => value.id === sheetId)
    if (index < 0) throw new ComputeError('COMPUTE_STALE_RESULT', '格式工作表已移除')
    model.sheets[index] = cloneModel(next)
  }
  if (request.operation === 'textToNumber') return api.commitWorkbookAsync(unitId, sheetFormatTaskLabel(request), apply, commitOptions)
  if (request.operation === 'numberFormat') return api.commitWorkbookWithValidation(unitId, sheetFormatTaskLabel(request), apply,
    async () => { await assertScope(); assertCurrent() }, commitOptions)
  return api.commitWorkbook(unitId, sheetFormatTaskLabel(request), apply, { ...commitOptions, recalculate: false })
}
