import { watch } from 'vue'
import type { CellRange } from '../domain/model.ts'
import type { Disposable } from './events.ts'
import type { OfficeStudio } from './office-studio.ts'
import type { OfficeComputeClient } from '../compute/client.ts'
import { ComputeError } from '../compute/errors.ts'
import { cloneModel } from '../domain/serialization.ts'
import { yieldFormulaHost } from '../compute/formula-workbook-codec.ts'
import { workbookTaskLifecycle } from '../platform/commands/workbook-task-lifecycle.ts'
import { resolveSheetRangeCommandTarget } from './sheet-range-editor-commands.ts'
import { applySheetFormatPainterCommand, captureSheetFormatPainterSource, previewSheetFormatPainterCommand,
  sheetFormatPainterTaskWork, sheetFormatPainterTargetRanges, type SheetFormatPainterSource } from '../features/sheet-workbench/sheet-format-painter.ts'
import { getSheetDrawingSelection } from './sheet-drawing-selection.ts'
import { readChartSheet } from '../features/charts/chart-sheet-model.ts'
import { formatPainterActionForCommand, SHEET_FORMAT_PAINTER_COMMAND_IDS, sheetFormatPainterCommandInput,
  SHEET_FORMAT_PAINTER_ASYNC_COMMAND_IDS, sheetFormatPainterInputSnapshot,
  type SheetFormatPainterCommandInput, type SheetFormatPainterState } from '../features/sheet-workbench/sheet-format-painter-session.ts'
import { planSheetRangeInWorker, sheetRangeAsyncOptions } from '../features/sheet-workbench/sheet-range-worker-plan.ts'
import { assertSheetRangeChangedValuesValid } from '../features/sheet-workbench/sheet-range-editor-validation.ts'
import { clearModeForCommand } from '../features/sheet-workbench/sheet-clear-command.ts'
import { sheetRangesEqual } from '../features/sheet-workbench/sheet-range-command.ts'
import { canViewWorksheetProtection } from '../features/sheet-protection/range-protection.ts'

function apiRange(unitId: string, sheetId: string, range: CellRange) {
  return { unitId, sheetId, startRow: range.startRow, endRow: range.endRow, startColumn: range.startCol, endColumn: range.endCol }
}
function applyCapturedFormat(
  api: OfficeStudio, input: SheetFormatPainterCommandInput, source: SheetFormatPainterSource, state: SheetFormatPainterState,
): boolean {
  const target = resolveSheetRangeCommandTarget(api, input)
  if (target.unitId !== state.unitId || !target.ranges.length) return false
  if (input.expectedRevision !== undefined && api.getWorkbookRevision(target.unitId) !== input.expectedRevision) throw new Error('工作簿已更改，请重新选择目标后应用格式刷。')
  const options = { mergeConfirmed: input.mergeConfirmed, userId: api.currentUserId, date1904: target.workbook.date1904,
    region: api.regionalSettings.region.value, styleContext: target.workbook }
  const preview = previewSheetFormatPainterCommand(target.sheet, source, target.ranges, options)
  if (preview.requiresConfirmation) {
    const request = { requestId: crypto.randomUUID(), sessionId: state.sessionId!, workbookId: target.unitId, sheetId: target.sheetId,
      sourceSheetId: state.sourceSheetId!, source: structuredClone(source), baseRevision: api.getWorkbookRevision(target.unitId),
      discardedContentCount: preview.discardedContentCount,
      input: { ...sheetFormatPainterInputSnapshot(input), unitId: target.unitId, sheetId: target.sheetId, ranges: target.ranges.map(range => ({ ...range })), sessionId: state.sessionId } }
    api.sheetFormatPainter.requestConfirmation(request)
    if (api.sheetFormatPainter.state.sessionId !== state.sessionId || api.sheetFormatPainter.state.confirmationId !== request.requestId) return false
    api.events.emit('SheetFormatPainterConfirmationRequested', structuredClone(request))
    return false
  }
  const selection = api.getSelectionState(), selectedRange = selection?.ranges[selection.activeRangeIndex]
  const original = target.ranges.at(-1), expanded = preview.ranges.at(-1)
  const selections = selection && original && expanded && !sheetRangesEqual(original, expanded)
    && selectedRange?.unitId === target.unitId && selectedRange.sheetId === target.sheetId
    && sheetRangesEqual(original, { startRow: selectedRange.startRow, endRow: selectedRange.endRow,
      startCol: selectedRange.startColumn, endCol: selectedRange.endColumn })
    ? { sheetId: target.sheetId, before: selection, after: { ranges: [apiRange(target.unitId, target.sheetId, expanded)],
      activeRangeIndex: 0, primary: { row: expanded.startRow, column: expanded.startCol } } }
    : undefined
  let contentChanged = false
  const changed = api.commitWorkbook(target.unitId, '应用格式刷', model => {
    const sheet = model.sheets.find(candidate => candidate.id === target.sheetId)!
    const result = applySheetFormatPainterCommand(sheet, source, target.ranges, { ...options, styleContext: model })
    contentChanged = result.contentChanged
    if (result.contentChanged) assertSheetRangeChangedValuesValid(target.sheet, model, target.sheetId)
  }, { recalculate: preview.added.length > 0 || preview.removed.length > 0, selections })
  if (changed && contentChanged) api.events.emit('SheetValueChanged', { workbookId: target.unitId, sheetId: target.sheetId,
    ranges: [...preview.ranges, ...preview.added, ...preview.removed].map(range => apiRange(target.unitId, target.sheetId, range)) })
  if (!changed && selections) api.setSelections(target.unitId, target.sheetId, selections.after.ranges, selections.after)
  // A successful redundant paint consumes ONCE, but never adds content history.
  return true
}

async function applyCapturedFormatAsync(api: OfficeStudio, compute: OfficeComputeClient, input: SheetFormatPainterCommandInput,
  source: SheetFormatPainterSource, state: SheetFormatPainterState): Promise<boolean> {
  const target = resolveSheetRangeCommandTarget(api, input), ranges = cloneModel(target.ranges)
  if (target.unitId !== state.unitId || !ranges.length) return false
  const options = sheetRangeAsyncOptions(input as unknown as Record<string, unknown>)
  const revision = api.getWorkbookRevision(target.unitId), history = api.editor.history.captureSavepoint(target.unitId).generation
  if (input.expectedRevision !== undefined && input.expectedRevision !== revision
    || input.expectedHistoryGeneration !== undefined && input.expectedHistoryGeneration !== history) throw new ComputeError('COMPUTE_STALE_RESULT', '格式刷请求的内容或历史已更改')
  const userId = api.currentUserId, region = api.regionalSettings.region.value, navigation = api.workbenchNavigationGeneration, host = input.host && { ...input.host }
  const painter = api.sheetFormatPainter
  const assertOwnerCurrent = () => {
    if (api.isDisposed || api.getWorkbookModel(target.unitId) !== target.workbook || api.getWorkbookRevision(target.unitId) !== revision
      || api.editor.history.captureSavepoint(target.unitId).generation !== history || api.currentUserId !== userId || api.regionalSettings.region.value !== region
      || painter.state.sessionId !== state.sessionId || painter.state.unitId !== target.unitId
      || host && (host.unitId !== target.unitId || host.sheetId !== target.sheetId || api.activeWorkbookId !== target.unitId
        || api.editor.state.activeKind !== 'workbook' || target.workbook.activeSheetId !== target.sheetId || api.workbenchNavigationGeneration !== navigation)) {
      throw new ComputeError('COMPUTE_STALE_RESULT', '格式刷的会话、内容、历史、用户、区域或宿主已更改')
    }
    api.assertCanViewWorksheet(target.unitId, state.sourceSheetId!); api.assertCanViewRange(target.unitId, state.sourceSheetId!, source.range)
    api.assertCanViewWorksheet(target.unitId, target.sheetId); api.assertCanEditWorksheet(target.unitId, target.sheetId)
  }
  const lifecycle = workbookTaskLifecycle({ signal: options.signal, timeoutMs: options.timeoutMs ?? 120_000 }, assertOwnerCurrent)
  const assertCurrent = lifecycle.check
  const assertScope = async (scope: readonly CellRange[]) => {
    assertCurrent()
    for (let index = 0; index < scope.length; index++) {
      api.assertCanViewRange(target.unitId, target.sheetId, scope[index]!); api.assertCanEditRange(target.unitId, target.sheetId, scope[index]!)
      if (index % 512 === 511) { await yieldFormulaHost(); assertCurrent() }
    }
  }
  try {
    await assertScope(ranges)
    const outcome = await planSheetRangeInWorker(target.workbook, { operation: 'formatPainter', sheetId: target.sheetId, ranges, source, mergeConfirmed: input.mergeConfirmed },
      { ...options, compute, revision, userId, region, assertCurrent, signal: lifecycle.signal,
        timeoutMs: Math.floor(lifecycle.remainingTimeoutMs()), ...sheetFormatPainterTaskWork(source, ranges, target.sheet.mergedRanges) })
    const details = outcome.details.formatPainter
    if (!details) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '格式刷计算结果缺失')
    await assertScope(details.permissionRanges); assertCurrent()
    const result = details.result
    if (JSON.stringify(result.ranges) !== JSON.stringify(sheetFormatPainterTargetRanges(source, ranges))) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '格式刷结果的目标几何与请求不一致')
    if (result.requiresConfirmation) {
      const request = { requestId: crypto.randomUUID(), sessionId: state.sessionId!, workbookId: target.unitId, sheetId: target.sheetId,
        sourceSheetId: state.sourceSheetId!, source: cloneModel(source), baseRevision: revision, asynchronous: true as const,
        discardedContentCount: result.discardedContentCount,
        input: { ...sheetFormatPainterInputSnapshot(input), unitId: target.unitId, sheetId: target.sheetId, ranges,
          expectedHistoryGeneration: history, sessionId: state.sessionId } }
      painter.requestConfirmation(request)
      if (painter.state.sessionId !== state.sessionId || painter.state.confirmationId !== request.requestId) return false
      api.events.emit('SheetFormatPainterConfirmationRequested', cloneModel(request))
      return false
    }
    if (!result.applied) return false
    const selection = api.getSelectionState(), selectedRange = selection?.ranges[selection.activeRangeIndex]
    const original = ranges.at(-1), expanded = result.ranges.at(-1)
    const selections = selection && original && expanded && !sheetRangesEqual(original, expanded)
      && selectedRange?.unitId === target.unitId && selectedRange.sheetId === target.sheetId
      && sheetRangesEqual(original, { startRow: selectedRange.startRow, endRow: selectedRange.endRow, startCol: selectedRange.startColumn, endCol: selectedRange.endColumn })
      ? { sheetId: target.sheetId, before: selection, after: { ranges: [apiRange(target.unitId, target.sheetId, expanded)],
        activeRangeIndex: 0, primary: { row: expanded.startRow, column: expanded.startCol } } } : undefined
    if (!result.changed) { if (selections) api.setSelections(target.unitId, target.sheetId, selections.after.ranges, selections.after); return true }
    const next = outcome.workbook.sheets.find(value => value.id === target.sheetId)
    if (!next || outcome.workbook.sheets.length !== target.workbook.sheets.length || outcome.workbook.sheets.some(value => !target.workbook.sheets.some(original => original.id === value.id))) {
      throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '格式刷候选工作表结构无效')
    }
    const changed = await api.commitWorkbookAsync(target.unitId, '应用格式刷', model => {
      assertCurrent()
      const index = model.sheets.findIndex(value => value.id === target.sheetId)
      if (index < 0) throw new ComputeError('COMPUTE_STALE_RESULT', '格式刷目标工作表已移除')
      // The decoded Worker candidate is a detached owner local to this command.
      model.sheets[index] = next
    }, { expectedRevision: revision, expectedHistoryGeneration: history, assertCurrent, preserveStyleInheritance: true,
      recalculate: result.contentChanged, selections, signal: lifecycle.signal, timeoutMs: Math.floor(lifecycle.remainingTimeoutMs()),
      onFormulaProgress: options.onProgress, onPivotProgress: options.onProgress, prepareAsyncView: true })
    if (changed && result.contentChanged) api.events.emit('SheetValueChanged', { workbookId: target.unitId, sheetId: target.sheetId,
      ranges: [...result.ranges, ...result.added, ...result.removed].map(range => apiRange(target.unitId, target.sheetId, range)) })
    return true
  } finally { lifecycle.dispose() }
}

/** All brush entry points share the same immutable session and document transaction. */
export function registerSheetFormatPainterCommands(api: OfficeStudio, compute?: OfficeComputeClient): Disposable {
  const painter = api.sheetFormatPainter
  const registrations = SHEET_FORMAT_PAINTER_COMMAND_IDS.map(id => api.registerCommand<SheetFormatPainterCommandInput | undefined, boolean>(id, params => {
    const input = sheetFormatPainterCommandInput(params), action = formatPainterActionForCommand(id, input)
    if (!action) return false
    const state = painter.state
    if (action.kind === 'cancel') {
      if (input.unitId !== undefined && input.unitId !== state.unitId) return false
      painter.cancel()
      return true
    }
    if (action.kind === 'cancel-confirmation') {
      if (input.unitId !== undefined && input.unitId !== state.unitId) return false
      return painter.cancelConfirmation(input.requestId)
    }
    if (action.kind === 'confirm') {
      const request = painter.getConfirmation()
      if (!input.requestId || !request || request.requestId !== input.requestId || request.sessionId !== state.sessionId) throw new Error('格式刷确认请求已经失效。')
      if (input.unitId !== undefined && input.unitId !== request.workbookId) throw new Error('目标工作簿与格式刷请求不一致。')
      if (input.expectedRevision !== undefined && input.expectedRevision !== request.baseRevision) throw new Error('格式刷确认版本无效。')
      const confirmed = { ...request.input, expectedRevision: request.baseRevision, mergeConfirmed: true, sessionId: request.sessionId }
      return painter.apply(request.workbookId, (source, current) => applyCapturedFormat(api, confirmed, source, current), request.sessionId)
    }
    if (action.kind === 'apply') {
      if (state.mode === 'off') return false
      if (state.confirmationId) return false
      return painter.apply(input.unitId ?? api.activeWorkbookId, (source, current) => applyCapturedFormat(api, input, source, current), input.sessionId)
    }
    if (action.kind === 'set-mode' && action.mode === 'off') {
      if (state.mode !== 'off' && input.unitId !== undefined && input.unitId !== state.unitId) return false
      painter.cancel()
      return true
    }
    if (state.mode !== 'off') {
      if (input.unitId !== undefined && input.unitId !== state.unitId) return false
      return action.kind === 'activate' ? painter.activate(state.unitId!, state.sourceSheetId!, () => null, action.continuous, action.legacyToggle)
        : painter.setMode(state.unitId!, state.sourceSheetId!, () => null, action.mode)
    }
    // Shared UI operations never fall through from a Docs/object context to stale cell coordinates.
    if (api.editor.state.activeKind !== 'workbook' || api.focusedWorkbenchUnitId !== api.activeWorkbookId) return false
    const target = resolveSheetRangeCommandTarget(api, input), range = target.ranges.at(-1)
    if (!range || readChartSheet(target.sheet)) return false
    if (!input.range && !input.ranges && !input.selections && getSheetDrawingSelection(api, target.unitId, target.sheetId).length) return false
    api.assertCanViewWorksheet(target.unitId, target.sheetId)
    const capture = () => captureSheetFormatPainterSource(target.sheet, range, api.currentUserId, target.workbook)
    return action.kind === 'activate' ? painter.activate(target.unitId, target.sheetId, capture, action.continuous, action.legacyToggle)
      : painter.setMode(target.unitId, target.sheetId, capture, action.mode)
  }))
  if (compute) for (const id of SHEET_FORMAT_PAINTER_ASYNC_COMMAND_IDS) registrations.push(api.registerCommand<SheetFormatPainterCommandInput | undefined, boolean>(id, async params => {
    const input = sheetFormatPainterCommandInput(params), action = formatPainterActionForCommand(id, input), state = painter.state
    if (action?.kind === 'confirm') {
      const request = painter.getConfirmation()
      if (!input.requestId || !request || request.requestId !== input.requestId || request.sessionId !== state.sessionId) throw new Error('格式刷确认请求已经失效。')
      if (input.unitId !== undefined && input.unitId !== request.workbookId) throw new Error('目标工作簿与格式刷请求不一致。')
      if (input.expectedRevision !== undefined && input.expectedRevision !== request.baseRevision) throw new Error('格式刷确认版本无效。')
      const confirmed = { ...request.input, ...sheetRangeAsyncOptions(input as unknown as Record<string, unknown>), expectedRevision: request.baseRevision,
        mergeConfirmed: true, sessionId: request.sessionId }
      return painter.applyAsync(request.workbookId, (source, current) => applyCapturedFormatAsync(api, compute, confirmed, source, current), request.sessionId)
    }
    if (action?.kind !== 'apply' || state.mode === 'off' || state.confirmationId) return false
    return painter.applyAsync(input.unitId ?? api.activeWorkbookId, (source, current) => applyCapturedFormatAsync(api, compute, input, source, current), input.sessionId)
  }, { asynchronous: true }))
  const stopState = watch(() => painter.state, state => api.events.emit('SheetFormatPainterStateChanged', { state: { ...state, sourceRange: state.sourceRange ? { ...state.sourceRange } : undefined } }), { flush: 'sync' })
  const stopContext = watch([() => api.editor.workbook.model, () => api.editor.state.activeKind, () => api.focusedWorkbenchUnitId,
    () => api.currentUserId] as const, ([workbook, kind, focused, user], [, , , previousUser]) => {
    const state = painter.state
    if (state.mode === 'off') return
    const source = workbook.sheets.find(sheet => sheet.id === state.sourceSheetId)
    if (user !== previousUser || kind !== 'workbook' || focused !== state.unitId || workbook.id !== state.unitId || !source || !canViewWorksheetProtection(source, user)) painter.cancel()
  }, { flush: 'sync' })
  const disposed = api.events.addEvent('WorkbookDisposed', event => { if (event.workbookId === painter.state.unitId) painter.cancel() })
  const clear = api.events.addEvent('CommandExecuted', event => {
    const mode = clearModeForCommand(event.id), owner = painter.state.unitId
    if (owner && (mode === 'format' || mode === 'all') && (event.unitId ?? api.activeWorkbookId) === owner) painter.cancel()
  })
  return { dispose: () => { stopState(); stopContext(); disposed.dispose(); clear.dispose(); registrations.forEach(command => command.dispose()); painter.cancel() } }
}
