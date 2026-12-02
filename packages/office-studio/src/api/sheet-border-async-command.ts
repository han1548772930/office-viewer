import type { OfficeStudio } from './office-studio.ts'
import type { OfficeComputeClient } from '../compute/client.ts'
import { ComputeError } from '../compute/errors.ts'
import { cloneModel } from '../domain/serialization.ts'
import { toExcelWorkbookView } from '../services/excelViewAdapter.ts'
import { borderFormatActionForCommand, sheetBorderFormatCommandInput, sheetBorderFormatInputRanges,
  type SheetBorderFormatState } from '../features/sheet-workbench/sheet-border-format-command.ts'
import { planSheetRangeInWorker, sheetRangeAsyncOptions } from '../features/sheet-workbench/sheet-range-worker-plan.ts'
import { expandSheetBorderRanges } from '../features/sheet-workbench/sheet-cell-border.ts'

/** The Studio owns pen state. This helper prepares one candidate and commits
 * only after validating its owner and every affected neighboring border. */
export async function executeSheetBorderFormatAsync(api: OfficeStudio, compute: OfficeComputeClient, id: string, raw: unknown): Promise<{
  accepted: boolean; unitId: string; sheetId: string; state: SheetBorderFormatState; previous: SheetBorderFormatState; publicationCurrent(): boolean
} | undefined> {
  const input = sheetBorderFormatCommandInput(raw), options = sheetRangeAsyncOptions(input as unknown as Record<string, unknown>)
  const unitId = input.unitId ?? api.activeWorkbookId, workbook = api.getWorkbookModel(unitId)
  if (!workbook) throw new Error(`Workbook not found: ${unitId}`)
  const selected = api.getSelection(), sheetId = input.sheetId ?? input.subUnitId ?? (selected?.unitId === unitId ? selected.sheetId : undefined) ?? workbook.activeSheetId
  if (input.sheetId !== undefined && input.subUnitId !== undefined && input.sheetId !== input.subUnitId) throw new TypeError('边框工作表标识不一致。')
  const ranges = sheetBorderFormatInputRanges(input) ?? (selected?.unitId === unitId && selected.sheetId === sheetId ? api.getSelections().map(range => ({
    startRow: range.startRow, endRow: range.endRow, startCol: range.startColumn, endCol: range.endColumn })) : [])
  if (!ranges.length) return undefined
  const previous = api.getSheetBorderFormatState(unitId, sheetId), action = borderFormatActionForCommand(id, input, previous)
  if (!action) return undefined
  const revision = api.getWorkbookRevision(unitId), generation = api.editor.history.captureSavepoint(unitId).generation
  for (const [value, actual] of [[input.expectedRevision, revision], [input.expectedHistoryGeneration, generation]]) {
    if (value !== undefined && (!Number.isSafeInteger(value) || value !== actual)) throw new ComputeError('COMPUTE_STALE_RESULT', '边框请求的内容或历史已更改')
  }
  const userId = api.currentUserId, region = api.regionalSettings.region.value, navigation = api.workbenchNavigationGeneration
  const sameHost = () => !input.host || input.host.unitId === unitId && input.host.sheetId === sheetId && api.activeWorkbookId === unitId
    && api.editor.state.activeKind === 'workbook' && api.getWorkbookModel(unitId)?.activeSheetId === sheetId && api.workbenchNavigationGeneration === navigation
  const assertCurrent = () => {
    if (options.signal?.aborted) throw new ComputeError('COMPUTE_CANCELLED', '边框操作已取消')
    if (api.isDisposed || api.getWorkbookModel(unitId) !== workbook || api.currentUserId !== userId || api.regionalSettings.region.value !== region
      || api.getWorkbookRevision(unitId) !== revision || api.editor.history.captureSavepoint(unitId).generation !== generation || !sameHost()
      || JSON.stringify(api.getSheetBorderFormatState(unitId, sheetId)) !== JSON.stringify(previous)) throw new ComputeError('COMPUTE_STALE_RESULT', '边框的内容、历史、笔型或宿主已更改')
    api.assertCanViewWorksheet(unitId, sheetId); api.assertCanEditWorksheet(unitId, sheetId)
    for (const range of ranges) { api.assertCanViewRange(unitId, sheetId, range); api.assertCanEditRange(unitId, sheetId, range) }
  }
  assertCurrent()
  let changed = false
  if (action.apply) {
    const expanded = expandSheetBorderRanges(ranges, workbook.sheets.find(sheet => sheet.id === sheetId)?.mergedRanges ?? [])
    const projected = expanded.reduce((cells, range) => cells + (Math.min(1_048_575, range.endRow + 1) - Math.max(0, range.startRow - 1) + 1)
      * (Math.min(16_383, range.endCol + 1) - Math.max(0, range.startCol - 1) + 1), 0)
    const outcome = await planSheetRangeInWorker(workbook, { operation: 'border', sheetId, ranges, action },
      { ...options, compute, revision, userId, region, assertCurrent, visitedCells: projected * 2, maxNewCells: projected })
    assertCurrent()
    for (const range of outcome.details.border!.affectedRanges) { api.assertCanViewRange(unitId, sheetId, range); api.assertCanEditRange(unitId, sheetId, range) }
    const next = outcome.workbook.sheets.find(sheet => sheet.id === sheetId)
    if (!next) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '边框结果缺少工作表')
    if (outcome.details.border!.changed) changed = api.commitWorkbook(unitId, action.state.type === 'none' ? '清除边框' : '设置边框', draft => {
      assertCurrent()
      const index = draft.sheets.findIndex(sheet => sheet.id === sheetId)
      if (index < 0) throw new ComputeError('COMPUTE_STALE_RESULT', '边框工作表已移除')
      draft.sheets[index] = cloneModel(next)
    }, { expectedRevision: revision, expectedHistoryGeneration: generation, recalculate: false, preserveStyleInheritance: true,
      prepareView: model => { toExcelWorkbookView(model) } })
  }
  const published = api.getWorkbookModel(unitId)
  return { accepted: action.apply, unitId, sheetId, state: action.state, previous, publicationCurrent: () => !api.isDisposed
    && api.getWorkbookModel(unitId) === published && api.getWorkbookRevision(unitId) === revision + (changed ? 1 : 0)
    && api.currentUserId === userId && api.regionalSettings.region.value === region && sameHost()
    && api.editor.history.captureSavepoint(unitId).generation === generation
    && JSON.stringify(api.getSheetBorderFormatState(unitId, sheetId)) === JSON.stringify(previous) }
}
