import { createPinia } from 'pinia'
import { computed, nextTick, ref, shallowRef, toRaw, watch } from 'vue'
import type { OfficeStudio } from '../../api/office-studio.ts'
import { createBlankWorkbook, type CellRange, type WorkbookModel } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { applyExcelWorkbookView, toExcelWorkbookView, toExcelWorkbookViewAsync, type ExcelWorkbookView } from '../../services/excelViewAdapter.ts'
import type { GridRange } from '../../rendering/spreadsheet/layout.ts'
import { applySheetViewFormatPainterCommand, captureSheetViewFormatPainterSource,
  sheetFormatPainterTargetRanges, sheetFormatPainterTaskWork, type SheetFormatPainterCanvasState, type SheetFormatPainterSource,
  type SheetFormatPainterResult } from '../../features/sheet-workbench/sheet-format-painter.ts'
import { formatPainterActionForCommand, SHEET_FORMAT_PAINTER_COMMANDS, sheetFormatPainterCommandInput,
  SHEET_FORMAT_PAINTER_ASYNC_COMMANDS, sheetFormatPainterInputSnapshot,
  type SheetFormatPainterCommandInput, type SheetFormatPainterConfirmationRequest, type SheetFormatPainterState } from '../../features/sheet-workbench/sheet-format-painter-session.ts'
import { useSheetFormatPainterStore } from '../../features/sheet-workbench/sheet-format-painter-store.ts'
import { assertSheetRangesEditable, sheetRangeCommandInputRanges } from '../../features/sheet-workbench/sheet-range-command.ts'
import { assertSheetRangeChangedValuesValid } from '../../features/sheet-workbench/sheet-range-editor-validation.ts'
import { canViewWorksheetProtection } from '../../features/sheet-protection/range-protection.ts'
import { captureSheetAxisCommandHost, type SheetAxisHostChangeOptions } from './sheet-axis-command-host.ts'
import { useSheetRangeTask, SHEET_RANGE_WORKER_THRESHOLD, type SheetRangeUiTask } from './use-sheet-range-task.ts'
import { ComputeError } from '../../compute/errors.ts'
import { planSheetRangeInWorker, type SheetRangeAsyncOptions } from '../../features/sheet-workbench/sheet-range-worker-plan.ts'

interface SheetFormatPainterContext {
  rangeTask?: SheetRangeUiTask
  studio(): OfficeStudio | undefined
  workbook(): ExcelWorkbookView
  sheetId(): string
  ranges(): CellRange[]
  userId(): string
  region(): string
  active(): boolean
  editing(): boolean
  canStart(): boolean
  hasObjectSelection(): boolean
  prepareView?(view: ExcelWorkbookView, previous: ExcelWorkbookView): ExcelWorkbookView | Promise<ExcelWorkbookView>
  prepareManualWorkerView?(model: WorkbookModel, previous: WorkbookModel, check: () => void): Promise<ExcelWorkbookView>
  readWorkbookView?(model: WorkbookModel, studio: OfficeStudio): ExcelWorkbookView
  applyView(view: ExcelWorkbookView): void
  selection(ranges: CellRange[]): void
  changed(recalculate: boolean, options?: SheetAxisHostChangeOptions): void
  focus(): void
  notify(message: string): void
}
type PendingPaint = { request: SheetFormatPainterConfirmationRequest; studio: OfficeStudio }
  | { request: SheetFormatPainterConfirmationRequest; signature: string }

// Keep the complete JSON boundary without materializing every nested Vue proxy
// for each command/publication check. Reactive ownership is still checked separately.
const viewSignature = (view: ExcelWorkbookView): string => JSON.stringify(toRaw(view))

/** Translates UI gestures to registered commands; it owns only confirmation and focus lifetimes. */
export function useSheetFormatPainter(context: SheetFormatPainterContext) {
  const standalone = useSheetFormatPainterStore(createPinia()), standaloneUnitId = crypto.randomUUID()
  const unitId = () => context.workbook().id ?? standaloneUnitId
  let hostGeneration = 0, ownsRangeTask = false
  const rangeTask = context.rangeTask ?? useSheetRangeTask(() => [context.studio(), unitId(), context.sheetId(), context.active(),
    context.editing(), context.userId(), context.region(), JSON.stringify(context.ranges())])
  watch(() => [context.studio(), unitId(), context.sheetId(), context.active(), context.editing(), context.userId(), context.region(),
    JSON.stringify(context.ranges())], () => { hostGeneration++; if (ownsRangeTask) rangeTask.cancel() }, { flush: 'sync' })
  const painter = computed(() => context.workbook().id && context.studio() ? context.studio()!.sheetFormatPainter : standalone)
  const painterState = computed(() => painter.value.state)
  const painterActive = computed(() => painterState.value.mode !== 'off' && painterState.value.unitId === unitId())
  const painterUnavailable = computed(() => !context.active() || context.editing() || !context.canStart()
    || context.hasObjectSelection() || !context.ranges().length)
  const formatPainterCanvas = computed<SheetFormatPainterCanvasState | null>(() => {
    const state = painterState.value
    if (!painterActive.value || state.mode === 'off' || !state.sourceSheetId || !state.sourceRange) return null
    return { mode: state.mode, sourceSheetId: state.sourceSheetId, sourceRange: {
      startRow: state.sourceRange.startRow, endRow: state.sourceRange.endRow,
      startColumn: state.sourceRange.startCol, endColumn: state.sourceRange.endCol,
    } }
  })
  const pending = shallowRef<PendingPaint | null>(null), painterError = ref('')
  const painterRequest = computed(() => pending.value?.request ?? null)

  function clearPainterSession(): void {
    if (ownsRangeTask) rangeTask.cancel()
    if (painter.value.state.unitId === unitId()) painter.value.cancel()
    pending.value = null
    painterError.value = ''
  }
  watch([context.studio, unitId, context.active, context.userId] as const, ([studio, id, active, user], [previous, previousId, , previousUser]) => {
    if (previous !== studio || previousId !== id || previousUser !== user || !active) {
      const store = previous?.sheetFormatPainter ?? standalone
      if (store.state.unitId === previousId) store.cancel()
    }
    pending.value = null
    painterError.value = ''
  }, { flush: 'sync' })
  watch(context.sheetId, () => {
    if (pending.value) painter.value.cancelConfirmation(pending.value.request.requestId)
    pending.value = null
    painterError.value = ''
  }, { flush: 'sync' })
  watch(() => {
    const source = context.workbook().sheets.find(sheet => sheet.id === painterState.value.sourceSheetId)
    return source ? canViewWorksheetProtection(source, context.userId()) : false
  }, viewable => {
    if (painterActive.value && !viewable) clearPainterSession()
  }, { flush: 'sync' })
  watch(painterState, state => {
    if (pending.value && pending.value.request.requestId !== state.confirmationId) { pending.value = null; painterError.value = '' }
  }, { flush: 'sync' })
  watch(context.studio, (studio, _previous, onCleanup) => {
    if (!studio) return
    const confirmation = studio.events.addEvent('SheetFormatPainterConfirmationRequested', request => {
      if (!context.active() || request.workbookId !== context.workbook().id || request.sheetId !== context.sheetId()) return
      if (painterState.value.sessionId !== request.sessionId || painterState.value.confirmationId !== request.requestId) return
      pending.value = { studio, request: cloneModel(request) }
      painterError.value = ''
    })
    const disposed = studio.events.addEvent('WorkbookDisposed', event => { if (event.workbookId === painterState.value.unitId) clearPainterSession() })
    const lifecycle = studio.events.addEvent('LifeCycleChanged', event => { if (event.stage === 'disposed') clearPainterSession() })
    onCleanup(() => { confirmation.dispose(); disposed.dispose(); lifecycle.dispose() })
  }, { immediate: true, flush: 'sync' })

  async function standalonePaint(input: SheetFormatPainterCommandInput, source: SheetFormatPainterSource, state: SheetFormatPainterState,
    signature?: string, forceWorker = false): Promise<boolean> {
    const host = captureSheetAxisCommandHost(context), current = host.view, store = painter.value,
      user = context.userId(), region = context.region(), sourceSignature = viewSignature(current), rangesSignature = JSON.stringify(context.ranges()), generation = hostGeneration
    const ownerCurrent = () => host.sourceCurrent() && painter.value === store && store.state.sessionId === state.sessionId
      && context.userId() === user && context.region() === region && !context.editing() && hostGeneration === generation
    if (signature !== undefined && viewSignature(current) !== signature) throw new Error('工作簿已更改，请取消后重新选择格式刷目标。')
    const targetId = input.sheetId ?? input.subUnitId ?? context.sheetId(), ranges = sheetRangeCommandInputRanges(input) ?? context.ranges()
    const useWorker = forceWorker || sheetFormatPainterTaskWork(source, ranges).visitedCells > SHEET_RANGE_WORKER_THRESHOLD
    const prepare = async (options: SheetRangeAsyncOptions) => {
      const assertCurrent = () => {
        if (options.signal?.aborted) throw new ComputeError('COMPUTE_CANCELLED', '格式刷操作已取消')
        if (!ownerCurrent()) throw new ComputeError('COMPUTE_STALE_RESULT', '格式刷宿主或会话已更改')
      }
      assertCurrent()
      const sourceSheet = toRaw(current).sheets.find(item => item.id === targetId)
      if (!sourceSheet) throw new Error('找不到目标工作表。')
      let candidate: ExcelWorkbookView
      let result: SheetFormatPainterResult
      if (useWorker) {
        const model = applyExcelWorkbookView(createBlankWorkbook(), toRaw(current), region)
        model.id = unitId()
        const target = model.sheets.find(item => item.id === targetId)!
        const outcome = await planSheetRangeInWorker(model, { operation: 'formatPainter', sheetId: targetId, ranges, source, mergeConfirmed: input.mergeConfirmed },
          { ...options, compute: rangeTask.compute, revision: 0, userId: user, region, assertCurrent,
            ...sheetFormatPainterTaskWork(source, ranges, target.mergedRanges) })
        assertCurrent()
        if (!outcome.details.formatPainter) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '格式刷计算结果缺失')
        result = outcome.details.formatPainter.result
        assertSheetRangesEditable(sourceSheet, outcome.details.formatPainter.permissionRanges, user)
        if (!result.applied || !result.changed) return { result, prepared: current }
        if (model.calculationMode === 'manual' && context.prepareManualWorkerView) {
          const prepared = await context.prepareManualWorkerView(outcome.workbook, model, assertCurrent)
          if (current.id === undefined) delete prepared.id
          assertCurrent()
          return { result, prepared }
        }
        candidate = await toExcelWorkbookViewAsync(outcome.workbook, { check: assertCurrent })
        if (current.id === undefined) delete candidate.id
      } else {
        candidate = cloneModel(toRaw(current))
        const sheet = candidate.sheets.find(item => item.id === targetId)!
        result = applySheetViewFormatPainterCommand(sheet, source, ranges, { mergeConfirmed: input.mergeConfirmed,
          userId: user, date1904: candidate.date1904 ?? sheet.date1904, region })
        if (result.contentChanged) {
          const before = applyExcelWorkbookView(createBlankWorkbook(), toRaw(current), region)
          assertSheetRangeChangedValuesValid(before.sheets.find(item => item.id === targetId)!, applyExcelWorkbookView(before, candidate, region),
            targetId, { userId: user, region })
        }
      }
      const prepared = result.applied && result.changed ? await (context.prepareView?.(candidate, cloneModel(toRaw(current))) ?? candidate) : candidate
      assertCurrent()
      return { result, prepared }
    }
    let outcome: { result: SheetFormatPainterResult; prepared: ExcelWorkbookView }
    if (useWorker) {
      ownsRangeTask = true
      try { outcome = await rangeTask.run('应用格式刷', prepare) } finally { ownsRangeTask = false }
    } else outcome = await prepare({})
    if (!ownerCurrent() || viewSignature(context.workbook()) !== sourceSignature || JSON.stringify(context.ranges()) !== rangesSignature) return false
    const { result, prepared } = outcome
    if (result.requiresConfirmation) {
      const request: SheetFormatPainterConfirmationRequest = { requestId: crypto.randomUUID(), sessionId: state.sessionId!,
        workbookId: unitId(), sheetId: targetId, sourceSheetId: state.sourceSheetId!, source: cloneModel(source), baseRevision: 0,
        discardedContentCount: result.discardedContentCount,
        input: { ...sheetFormatPainterInputSnapshot(input), unitId: unitId(), sheetId: targetId, ranges: ranges.map(range => ({ ...range })), sessionId: state.sessionId },
        ...(useWorker ? { asynchronous: true as const } : {}) }
      painter.value.requestConfirmation(request)
      if (painterState.value.sessionId !== request.sessionId || painterState.value.confirmationId !== request.requestId) return false
      pending.value = { request, signature: viewSignature(current) }
      painterError.value = ''
      return false
    }
    if (!result.applied) return false
    if (result.changed) {
      const expected = viewSignature(prepared)
      context.applyView(prepared)
      if (!host.sameTarget() || viewSignature(context.workbook()) !== expected) return true
      const published = context.workbook()
      context.changed(!context.prepareView && result.contentChanged, { current: () => host.sameTarget() && context.workbook() === published
        && viewSignature(context.workbook()) === expected })
    }
    if (host.sameTarget() && targetId === context.sheetId()) context.selection(result.ranges)
    return true
  }
  async function runFormatPainterCommand(commandId: string, params?: unknown): Promise<boolean> {
    const supplied = sheetFormatPainterCommandInput(params), action = formatPainterActionForCommand(commandId, supplied)
    if (!action || !context.active()) return false
    if (supplied.unitId !== undefined && supplied.unitId !== unitId()) return false
    if ((action.kind === 'apply' || action.kind === 'confirm') && context.editing()) return false
    if ((action.kind === 'activate' || action.kind === 'set-mode' && action.mode !== 'off') && !painterActive.value && painterUnavailable.value) return false
    const input: SheetFormatPainterCommandInput = { ...supplied, unitId: supplied.unitId ?? unitId(),
      sheetId: supplied.sheetId ?? supplied.subUnitId ?? context.sheetId(), ranges: supplied.ranges ?? supplied.selections ?? (supplied.range ? [supplied.range] : context.ranges()) }
    const studio = context.studio()
    if (studio && context.workbook().id) {
      const isPaint = action.kind === 'apply' || action.kind === 'confirm', source = isPaint ? painter.value.getSource() : null
      const ranges = isPaint ? action.kind === 'confirm' ? sheetRangeCommandInputRanges(painter.value.getConfirmation()?.input) : sheetRangeCommandInputRanges(input) : undefined
      const actualRanges = source && ranges ? sheetFormatPainterTargetRanges(source, ranges) : undefined
      const revision = studio.getWorkbookRevision(input.unitId!)
      const host = captureSheetAxisCommandHost(context), generation = hostGeneration
      const asynchronous = isPaint && source && ranges && (commandId.endsWith('-async') || painter.value.getConfirmation()?.asynchronous
        || sheetFormatPainterTaskWork(source, ranges).visitedCells > SHEET_RANGE_WORKER_THRESHOLD)
      let accepted: boolean
      if (asynchronous) {
        ownsRangeTask = true
        try {
          accepted = await rangeTask.run('应用格式刷', options => studio.executeCommand<SheetFormatPainterCommandInput, boolean>(
            action.kind === 'confirm' ? SHEET_FORMAT_PAINTER_ASYNC_COMMANDS.confirm : SHEET_FORMAT_PAINTER_ASYNC_COMMANDS.apply,
            { ...input, ...options, expectedRevision: supplied.expectedRevision ?? revision, host: { unitId: input.unitId!, sheetId: input.sheetId! } }),
            { committed: result => result === true })
        } finally { ownsRangeTask = false }
      } else accepted = studio.executeCommandSync<SheetFormatPainterCommandInput, boolean>(commandId, input)
      if (accepted && isPaint && host.sameTarget()) {
        const model = studio.getWorkbookModel(input.unitId!)
        if (model) context.applyView(context.readWorkbookView?.(model, studio) ?? toExcelWorkbookView(model))
        if (studio.getWorkbookRevision(input.unitId!) !== revision) context.changed(false)
        if (actualRanges && generation === hostGeneration && input.sheetId === context.sheetId()) context.selection(actualRanges)
      }
      return accepted
    }
    if (action.kind === 'cancel') { clearPainterSession(); return true }
    if (action.kind === 'cancel-confirmation') {
      if (input.unitId !== painterState.value.unitId) return false
      return painter.value.cancelConfirmation(input.requestId)
    }
    if (action.kind === 'confirm') {
      const request = painter.value.getConfirmation(), state = pending.value
      if (!request || !state || 'studio' in state || request.requestId !== input.requestId) throw new Error('格式刷确认请求已经失效。')
      return painter.value.applyAsync(request.workbookId, (source, current) => standalonePaint({ ...request.input, mergeConfirmed: true }, source, current, state.signature,
        !!request.asynchronous || commandId.endsWith('-async')), request.sessionId)
    }
    if (action.kind === 'apply') {
      if (painterState.value.confirmationId) return false
      return painter.value.applyAsync(input.unitId!, (source, current) => standalonePaint(input, source, current, undefined, commandId.endsWith('-async')), input.sessionId)
    }
    if (action.kind === 'set-mode' && action.mode === 'off') { clearPainterSession(); return true }
    const sheet = context.workbook().sheets.find(item => item.id === input.sheetId), range = sheetRangeCommandInputRanges(input)?.at(-1)
    if (!sheet || !range) return false
    const capture = () => captureSheetViewFormatPainterSource(sheet, range, context.userId())
    return action.kind === 'activate' ? painter.value.activate(input.unitId!, sheet.id, capture, action.continuous, action.legacyToggle)
      : painter.value.setMode(input.unitId!, sheet.id, capture, action.mode)
  }
  async function armFormatPainter(continuous = false): Promise<void> {
    try {
      if (await runFormatPainterCommand(continuous ? SHEET_FORMAT_PAINTER_COMMANDS.continuous : SHEET_FORMAT_PAINTER_COMMANDS.activate)) context.focus()
    } catch (error: unknown) { context.notify(error instanceof Error ? error.message : '无法采样格式刷。') }
  }
  async function cancelFormatPainter(): Promise<void> {
    try { await runFormatPainterCommand(SHEET_FORMAT_PAINTER_COMMANDS.cancel) }
    catch (error: unknown) { context.notify(error instanceof Error ? error.message : '无法取消格式刷。') }
  }
  async function finishFormatPainterSelection(event: { canceled: boolean; ranges: GridRange[]; key: string }): Promise<void> {
    if (event.canceled || !painterActive.value || !context.active() || context.hasObjectSelection()) return
    try {
      await runFormatPainterCommand(SHEET_FORMAT_PAINTER_COMMANDS.apply, { sessionId: painterState.value.sessionId,
        ranges: event.ranges.map(range => ({ startRow: range.startRow, endRow: range.endRow, startCol: range.startColumn, endCol: range.endColumn })) })
    } catch (error: unknown) { context.notify(error instanceof Error ? error.message : '格式刷应用失败，数据没有修改。') }
  }
  async function cancelPainterConfirmation(): Promise<void> {
    if (!pending.value) return
    try { await runFormatPainterCommand(SHEET_FORMAT_PAINTER_COMMANDS.cancelConfirmation, { requestId: pending.value.request.requestId }) }
    catch (error: unknown) { painterError.value = error instanceof Error ? error.message : '无法取消格式刷确认。' }
  }
  async function confirmPainter(): Promise<void> {
    if (!pending.value) return
    try { await runFormatPainterCommand(SHEET_FORMAT_PAINTER_COMMANDS.confirm, { requestId: pending.value.request.requestId, expectedRevision: pending.value.request.baseRevision }) }
    catch (error: unknown) { painterError.value = error instanceof Error ? error.message : '格式刷应用失败，数据没有修改。' }
  }
  function afterPainterClose(): void { void nextTick(() => { if (context.active() && !pending.value && !context.editing()) context.focus() }) }
  return { painterActive, painterUnavailable, formatPainterCanvas, painterRequest, painterError,
    runFormatPainterCommand, armFormatPainter, cancelFormatPainter, clearPainterSession,
    finishFormatPainterSelection, confirmPainter, cancelPainterConfirmation, afterPainterClose }
}
