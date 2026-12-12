import { computed, nextTick, onScopeDispose, ref, shallowRef, watch } from 'vue'
import type { OfficeStudio } from '../../api/office-studio.ts'
import { createSparklineSamplesHostReader, type SparklineSamplesHost } from '../../api/sparkline-samples-context.ts'
import { FWorkbook } from '../../api/facade.ts'
import { bindSheetPrintEditor, getSheetPrintRuntimeGeneration, getSheetPrintRuntimeSettings, type SheetPrintScreenshotOptions } from '../../api/sheet-print-editors.ts'
import { sheetPrintPublicLayoutConfig } from '../../api/sheet-print-public.ts'
import { createBlankWorkbook, type CellRange, type WorkbookModel } from '../../domain/model.ts'
import type { SheetPrintSelection, SheetPrintSettings } from '../../domain/sheet-print.ts'
import type { SheetWatermarkUser } from '../../domain/sheet-watermark.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { applyExcelWorkbookView, toExcelWorkbookView, type ExcelWorkbookView } from '../../services/excelViewAdapter.ts'
import { canEditWorksheetProtection, canViewProtectedRanges, canViewWorksheetProtection } from '../../features/sheet-protection/range-protection.ts'
import { SHEET_PRINT_COMMANDS, sheetPrintCommandInput, type SheetPrintAction, type SheetPrintCommandInput } from '../../features/sheet-print/sheet-print-commands.ts'
import { createSheetPrintSettings, normalizeSheetPrintSettings } from '../../features/sheet-print/sheet-print-model.ts'
import { prepareSheetPrint, type PreparedSheetPrint } from '../../features/sheet-print/sheet-print-preparation.ts'
import { outputSheetPrint } from '../../features/sheet-print/sheet-print-output.ts'
import { writeSheetScreenshotClipboard } from '../../features/sheet-print/sheet-print-screenshot.ts'
import { captureSheetAxisCommandHost, type SheetAxisHostChangeOptions } from './sheet-axis-command-host.ts'

interface Context {
  studio(): OfficeStudio | undefined; workbook(): ExcelWorkbookView; sheetId(): string; userId(): string; active(): boolean; finishEdit(): boolean
  ranges(): CellRange[]; locale(): string; user(): SheetWatermarkUser; canCopy(sheetId: string, range: CellRange): boolean
  captureScreenshot(range: CellRange, includeHeaders: boolean, presentationType?: SheetPrintScreenshotOptions['presentationType']): string | false
  prepareScreenshot?(range: CellRange): Promise<void>
  applyView(next: ExcelWorkbookView): void; changed(options?: SheetAxisHostChangeOptions): void; focus(): void; notify(message: string): void
}
interface Owner {
  host: ReturnType<typeof captureSheetAxisCommandHost>; revision?: number; history?: number; output?: number; runtime?: number; watermark?: number; chartTheme?: number
  userId: string; profile: string; locale: string; signature?: string; model?: WorkbookModel; generation: number
  sparkline: SparklineSamplesHost
}
export function useSheetPrint(context: Context) {
  const readSparklineHost = createSparklineSamplesHostReader(), sparklineSourceEpoch = ref(0)
  const open = ref(false), gridOpen = ref(false), gridVisible = ref(true), busy = ref(false), printing = ref(false), outputPreparing = ref(false), error = ref(''), pageIndex = ref(0),
    progress = ref<{ stage: string; completed: number; total: number }>(), settings = shallowRef<SheetPrintSettings>(createSheetPrintSettings()), prepared = shallowRef<PreparedSheetPrint>()
  const ignorePrintArea = ref(false)
  const dialogDraft = ref(false), gridDraft = ref(false), dialogSession = ref(0), gridSession = ref(0)
  const rangesPending = computed(() => dialogDraft.value || gridDraft.value)
  function setRangePending(surface: 'dialog' | 'grid', value: boolean): void {
    if (surface === 'dialog' && open.value) dialogDraft.value = value
    if (surface === 'grid' && gridOpen.value) gridDraft.value = value
  }
  watch(open, value => { if (value) dialogSession.value++; else dialogDraft.value = false }, { flush: 'sync' })
  watch(gridOpen, value => { if (value) gridSession.value++; else gridDraft.value = false }, { flush: 'sync' })
  let owner: Owner | undefined, controller: AbortController | undefined, disposed = false, generation = 0, requestGeneration = 0,
    debounce: ReturnType<typeof setTimeout> | undefined, closeCurrent: (() => boolean) | undefined
  const pending = computed(() => open.value || printing.value || outputPreparing.value), pages = computed(() => prepared.value?.plan.pages ?? []),
    currentPage = computed(() => pages.value[Math.min(pageIndex.value, Math.max(0, pages.value.length - 1))])
  function capture(): Owner {
    const host = captureSheetAxisCommandHost(context), studio = host.studio, id = host.view.id
    return { host, userId: context.userId(), profile: JSON.stringify(context.user()), locale: context.locale(), generation,
      sparkline: readSparklineHost({ studio, view: host.view, userId: context.userId(), current: host.sourceCurrent }),
      ...(studio && id ? { model: studio.getWorkbookModel(id), revision: studio.getWorkbookRevision(id), history: studio.editor.history.captureSavepoint(id).generation,
        output: studio.getWorkbookOutputPermissionGeneration(id), runtime: getSheetPrintRuntimeGeneration(studio), watermark: studio.instanceSheetWatermarkGeneration, chartTheme: studio.chartThemes.revision.value }
        : { signature: JSON.stringify(host.view) }) }
  }
  function current(state: Owner): boolean {
    const studio = state.host.studio, id = state.host.view.id
    const valid = !disposed && state.generation === generation && state.host.sourceCurrent() && context.userId() === state.userId
      && JSON.stringify(context.user()) === state.profile && context.locale() === state.locale
      && (studio && id ? !studio.isDisposed && studio.getWorkbookModel(id) === state.model && studio.getWorkbookRevision(id) === state.revision
        && studio.editor.history.captureSavepoint(id).generation === state.history && studio.getWorkbookOutputPermissionGeneration(id) === state.output
        && getSheetPrintRuntimeGeneration(studio) === state.runtime && studio.instanceSheetWatermarkGeneration === state.watermark && studio.chartThemes.revision.value === state.chartTheme
        : JSON.stringify(context.workbook()) === state.signature)
    if (!valid) return false
    try { state.sparkline.assertCurrent(); return true } catch { return false }
  }
  function assertCurrent(state: Owner): void { if (!current(state)) throw new Error('打印来源、用户、权限或编辑器宿主已经改变，请重新打开。') }
  function assertPrint(state: Owner, targets: Array<{ sheetId: string; range: CellRange }>): void {
    assertCurrent(state)
    const studio = state.host.studio, id = state.host.view.id
    if (studio && id) { studio.assertCanPrintWorkbook(id, targets); return }
    for (const target of targets) {
      const sheet = context.workbook().sheets.find(sheet => sheet.id === target.sheetId)
      if (!sheet || !canViewWorksheetProtection(sheet, state.userId) || !canViewProtectedRanges(sheet, [target.range], state.userId)) throw new Error('没有查看完整打印区域的权限。')
    }
  }
  function selections(state: Owner): SheetPrintSelection[] {
    const studio = state.host.studio, id = state.host.view.id
    if (!studio || !id) return [{ sheetId: state.host.sheetId, ranges: cloneModel(context.ranges()) }]
    return context.workbook().sheets.flatMap(sheet => {
      const selected = studio.sheetSelections.get(id, sheet.id)
      return selected?.ranges.length ? [{ sheetId: sheet.id, ranges: selected.ranges.map(({ startRow, endRow, startCol, endCol }) => ({ startRow, endRow, startCol, endCol })) }] : []
    })
  }
  function stopJob(): void {
    requestGeneration++; if (debounce) { clearTimeout(debounce); debounce = undefined }
    controller?.abort(); controller = undefined; prepared.value?.dispose(); prepared.value = undefined; busy.value = false; printing.value = false
  }
  function reset(): void { stopJob(); outputPreparing.value = false; owner = undefined; open.value = false; gridOpen.value = false; ignorePrintArea.value = false; closeCurrent = undefined }
  function report(reason: unknown): void { error.value = reason instanceof Error ? reason.message : '无法完成打印。'; context.notify(error.value) }
  function eventConfig() { return { layoutConfig: sheetPrintPublicLayoutConfig(settings.value.layout), renderConfig: cloneModel(settings.value.render) } }
  async function refresh(forOutput = false): Promise<boolean> {
    stopJob()
    if ((!open.value && !gridOpen.value && !forOutput) || disposed) return false
    const state = owner = capture(), task = controller = new AbortController(), token = requestGeneration
    const valid = () => owner === state && requestGeneration === token && current(state) && !task.signal.aborted
    busy.value = true; error.value = ''; progress.value = undefined
    try {
      assertCurrent(state)
      const base = state.model ?? applyExcelWorkbookView(createBlankWorkbook(), context.workbook()), snapshot = cloneModel(base),
        studio = state.host.studio, source = studio ? studio.applyInstanceSheetWatermark(snapshot) : snapshot
      source.id ??= state.host.view.id ?? 'standalone-print'
      const result = await prepareSheetPrint(source, settings.value, { defaultNoteSize: studio?.defaultNoteSize, signal: task.signal, current: valid, activeSheetId: state.host.sheetId,
        formulaWorkerFactory: studio && (() => studio.createAuxiliaryWorker('formulaExpressions', source.id)),
        computeClientFactory: studio && (() => studio.createComputeClient()),
        mathWorkerFactory: studio && (() => studio.createAuxiliaryWorker('documentMath', source.id)),
        selections: selections(state), ignorePrintArea: open.value && ignorePrintArea.value, userId: state.userId, user: context.user(), locale: state.locale, modelRevision: state.revision ?? 0,
        chartStatisticsService: studio?.chartStatisticsService, slicerMemberQueryService: studio?.slicerMemberQueryService, chartThemes: studio?.chartThemes,
        sparklineSamplesService: studio?.sparklineSamplesService, sparklineContext: state.sparkline.context,
        assertSparklineCurrent: state.sparkline.assertCurrent, canReadSparklineSource: state.sparkline.canReadSource,
        assertPrintTargets: targets => assertPrint(state, targets), onProgress: (stage, completed, total) => { if (valid()) progress.value = { stage, completed, total } } })
      if (!valid()) { result.dispose(); return false }
      prepared.value = result; pageIndex.value = Math.min(pageIndex.value, result.plan.pages.length - 1); return true
    } catch (reason) { if (!task.signal.aborted && owner === state) report(reason); return false }
    finally { if (controller === task) busy.value = false }
  }
  async function show(grid = false): Promise<boolean> {
    const reuse = !!owner && current(owner) && (open.value || gridOpen.value)
    if (disposed || !context.active() || printing.value || !reuse && !context.finishEdit()) return false
    const state = capture(), studio = state.host.studio, id = state.host.view.id
    try {
      assertCurrent(state)
      if (studio && id) {
        if (!studio.getWorkbookOutputPermissions(id).print) throw new Error('当前用户没有工作簿打印权限。')
        studio.assertCanViewWorksheet(id, state.host.sheetId)
        if (!grid) {
          const workbook = new FWorkbook(studio, id), worksheet = workbook.getSheetBySheetId(state.host.sheetId)
          if (!worksheet) return false
          const event = { workbook, worksheet, cancel: false }; studio.events.emit('BeforeSheetPrintOpen', event); assertCurrent(state)
          if (event.cancel || rangesPending.value) return false
        }
      }
      if (!reuse) settings.value = studio && id ? getSheetPrintRuntimeSettings(studio, id) : normalizeSheetPrintSettings(context.workbook().printSettings ?? createSheetPrintSettings())
      if (grid) gridOpen.value = true
      else { if (!open.value) ignorePrintArea.value = false; open.value = true }
      pageIndex.value = 0; const ready = await refresh()
      if (ready && !grid && owner && current(owner) && studio && id) {
        const workbook = new FWorkbook(studio, id), worksheet = workbook.getSheetBySheetId(state.host.sheetId)
        if (worksheet) studio.publishObserverEvent('SheetPrintOpen', () => ({ workbook, worksheet }), () => !!owner && current(owner))
      }
      return ready
    } catch (reason) { report(reason); return false }
  }
  function update(value: SheetPrintSettings): void {
    if (printing.value) return
    try {
      const next = normalizeSheetPrintSettings(value), studio = context.studio(), id = context.workbook().id
      if (studio && id) { studio.executeCommandSync(SHEET_PRINT_COMMANDS.preview, { unitId: id, sheetId: context.sheetId(), settings: next }); return }
      settings.value = next; stopJob()
      debounce = setTimeout(() => { debounce = undefined; void refresh() }, 180)
    } catch (reason) { report(reason) }
  }
  function setIgnorePrintArea(value: boolean): void {
    if (!open.value || printing.value || value === ignorePrintArea.value) return
    ignorePrintArea.value = value
    pageIndex.value = 0
    void refresh()
  }
  function cancel(force = false): boolean {
    const state = owner, studio = state?.host.studio
    if (!force && state && studio && current(state)) {
      const event = { ...eventConfig(), cancel: false }; studio.events.emit('BeforeSheetPrintCanceled', event)
      if (event.cancel || owner !== state || !current(state)) return false
    }
    if (state) closeCurrent = () => current(state)
    const config = eventConfig()
    open.value = false; ignorePrintArea.value = false; if (force) gridOpen.value = false; outputPreparing.value = false; stopJob(); owner = undefined
    if (studio && state && current(state)) studio.publishObserverEvent('SheetPrintCanceled', () => ({ layoutConfig: { ...config.layoutConfig, subUnitIds: config.layoutConfig.subUnitIds.map(target => typeof target === 'string' ? target : { ...target, range: { ...target.range } }) }, renderConfig: cloneModel(config.renderConfig) }), () => current(state))
    if (gridOpen.value && !force) { void refresh() }
    return true
  }
  function afterClose(): void { const restore = closeCurrent; closeCurrent = undefined; void nextTick(() => { if (restore?.() && !pending.value) context.focus() }) }
  async function confirmJob(): Promise<boolean> {
    if (printing.value || disposed || rangesPending.value) return false
    if (!prepared.value) {
      if (!open.value && !gridOpen.value) {
        if (!context.active() || !context.finishEdit()) return false
        outputPreparing.value = true
        const studio = context.studio(), id = context.workbook().id
        settings.value = studio && id ? getSheetPrintRuntimeSettings(studio, id) : normalizeSheetPrintSettings(context.workbook().printSettings ?? createSheetPrintSettings())
        if (!await refresh(true)) return false
      }
      else if (!await refresh()) return false
    }
    const state = owner, source = prepared.value
    if (!state || !source || rangesPending.value) return false
    const task = controller ??= new AbortController(), studio = state.host.studio
    let outputClosed = false, restoreGrid = false
    const restoreGridAfterPrint = () => {
      if (outputClosed && restoreGrid && gridOpen.value && !open.value && owner === state && !task.signal.aborted && current(state)) {
        restoreGrid = false
        void refresh()
      }
    }
    try {
      assertPrint(state, source.plan.targets)
      if (studio) { const event = { ...eventConfig(), cancel: false }; studio.events.emit('BeforeSheetPrintConfirm', event); assertCurrent(state); if (event.cancel) return false }
      if (rangesPending.value || owner !== state || source !== prepared.value || task.signal.aborted) return false
      printing.value = true; error.value = ''
      const done = await outputSheetPrint(source, { signal: task.signal, current: () => owner === state && current(state),
        beforePrint: () => assertPrint(state, source.plan.targets), onProgress: (stage, completed, total) => { progress.value = { stage, completed, total } },
        onPrintClosed: () => { outputClosed = true; restoreGridAfterPrint() } })
      assertCurrent(state)
      if (done && studio) studio.publishObserverEvent('SheetPrintConfirmed', eventConfig, () => current(state))
      // Keep the job alive for afterprint; navigation/unmount still aborts it.
      restoreGrid = open.value && ignorePrintArea.value
      open.value = false; ignorePrintArea.value = false; printing.value = false; closeCurrent = () => current(state)
      if ((!gridOpen.value || restoreGrid) && prepared.value === source) { prepared.value = undefined; source.dispose() }
      restoreGridAfterPrint()
      return done
    } catch (reason) { if (!task.signal.aborted) report(reason); return false }
    finally { if (owner === state) printing.value = false }
  }
  async function confirm(): Promise<boolean> {
    try { return await confirmJob() }
    catch (reason) { report(reason); return false }
    finally { outputPreparing.value = false }
  }
  async function saveSettings(): Promise<boolean> {
    const state = owner
    if (!state || busy.value || printing.value || rangesPending.value) return false
    try {
      assertCurrent(state)
      const studio = state.host.studio, id = state.host.view.id, wasOpen = open.value, wasGrid = gridOpen.value
      if (studio && id) {
        const changed = studio.executeCommandSync(SHEET_PRINT_COMMANDS.set, { unitId: id, sheetId: state.host.sheetId, settings: settings.value,
          expectedRevision: state.revision, expectedHistoryGeneration: state.history, expectedUserId: state.userId }) === true
        const model = studio.getWorkbookModel(id)
        const valid = () => state.host.sameTarget() && context.userId() === state.userId && studio.getWorkbookModel(id) === model
          && studio.getWorkbookRevision(id) === (state.revision ?? 0) + (changed ? 1 : 0) && studio.editor.history.captureSavepoint(id).generation === state.history
        if (changed && model && valid()) { context.applyView(toExcelWorkbookView(model)); if (valid()) context.changed({ syncSelection: false, current: valid }) }
        if (valid()) { open.value = wasOpen; gridOpen.value = wasGrid; owner = capture(); await refresh() }
        return changed
      }
      if (!context.workbook().sheets.every(sheet => canEditWorksheetProtection(sheet, state.userId) && canViewWorksheetProtection(sheet, state.userId))) throw new Error('没有保存工作簿页面设置的权限。')
      const view = cloneModel(context.workbook()); view.printSettings = normalizeSheetPrintSettings(settings.value)
      context.applyView(view); context.changed({ syncSelection: false }); open.value = wasOpen; gridOpen.value = wasGrid; owner = capture(); await refresh(); return true
    } catch (reason) { report(reason); return false }
  }
  function screenshot(options: SheetPrintScreenshotOptions): string | false {
    try {
      const state = capture(); assertCurrent(state)
      if (options.sheetId !== state.host.sheetId) return false
      const range = options.range ?? context.ranges()[0]
      if (!range || !context.canCopy(options.sheetId, range)) throw new Error('没有复制截图区域的权限。')
      const source = context.captureScreenshot(range, options.includeHeaders === true, options.presentationType)
      assertCurrent(state); return source
    } catch (reason) { report(reason); return false }
  }
  async function saveScreenshotToClipboard(): Promise<boolean> {
    const state = capture(), range = context.ranges()[0]
    if (!range) return false
    try {
      const source = (async () => {
        await context.prepareScreenshot?.(range)
        assertCurrent(state)
        const image = screenshot({ sheetId: state.host.sheetId, range })
        if (!image) throw new Error('无法生成当前选区截图。')
        return image
      })()
      return await writeSheetScreenshotClipboard(source, () => current(state) && context.canCopy(state.host.sheetId, range))
    } catch (reason) { report(reason); return false }
  }
  function execute(action: SheetPrintAction, input: SheetPrintCommandInput): boolean | Promise<boolean> {
    if (action === 'cancel') return cancel()
    if (action === 'closeGrid') { const state = owner; gridOpen.value = false; if (!open.value) { if (state) closeCurrent = () => current(state); stopJob(); owner = undefined }; return true }
    if (action === 'screenshot') return saveScreenshotToClipboard()
    if (action === 'updateLayout' || action === 'updateRender' || action === 'preview') {
      const studio = context.studio(), id = context.workbook().id
      if (studio && id) {
        settings.value = action === 'preview' && input.settings ? normalizeSheetPrintSettings(input.settings) : getSheetPrintRuntimeSettings(studio, id)
        stopJob(); if (open.value || gridOpen.value) debounce = setTimeout(() => { debounce = undefined; void refresh() }, 180)
      }
      return true
    }
    if (input.unitId !== (context.workbook().id ?? 'standalone-print')) return false
    if (rangesPending.value) return false
    if (action === 'open') return show()
    if (action === 'openGrid') return show(true)
    if (action === 'confirm') return confirm()
    if (action === 'print') { void confirm(); return true }
    return false
  }
  async function run(commandId: string, raw?: unknown): Promise<void> {
    try {
      if (raw !== undefined && (!raw || typeof raw !== 'object' || Array.isArray(raw) || ![Object.prototype, null].includes(Object.getPrototypeOf(raw))
        || Object.getOwnPropertySymbols(raw).length || Object.values(Object.getOwnPropertyDescriptors(raw)).some(field => !field.enumerable || !('value' in field)))) throw new TypeError('打印命令参数无效。')
      const unitId = context.workbook().id ?? 'standalone-print', input = sheetPrintCommandInput({ unitId, sheetId: context.sheetId(), ...(raw && typeof raw === 'object' ? raw : {}) }), studio = context.studio(),
        action = Object.entries(SHEET_PRINT_COMMANDS).find(([, id]) => id === commandId)?.[0]
      if (!action) return
      if (studio && context.workbook().id) await studio.executeCommand(commandId, input)
      else if (action !== 'set') await execute(action as SheetPrintAction, input)
    } catch (reason) { report(reason) }
  }
  watch([context.studio, () => context.workbook().id], ([studio, id], _previous, cleanup) => {
    if (!studio || !id || studio.isDisposed || !studio.getWorkbookModel(id)) return
    const binding = bindSheetPrintEditor(studio, id, { execute, getScreenshot: screenshot, saveScreenshotToClipboard, dispose: reset })
    cleanup(() => binding.dispose())
  }, { immediate: true, flush: 'sync' })
  watch(context.studio, (studio, _previous, cleanup) => {
    if (!studio) return
    const changed = () => { sparklineSourceEpoch.value++ }
    const listeners = [studio.events.addEvent('ContentChanged', event => { if (event.kind === 'workbook') changed() }),
      studio.events.addEvent('ContentReadPermissionChanged', changed), studio.events.addEvent('WorkbookCreated', changed),
      studio.events.addEvent('WorkbookDisposed', changed), studio.getFormulaCustomFunctions().onInvalidated(changed)]
    cleanup(() => { for (const listener of listeners) listener.dispose() })
  }, { immediate: true, flush: 'sync' })
  watch([context.active, context.sheetId, context.userId, context.locale, () => JSON.stringify(context.user()), context.workbook,
    sparklineSourceEpoch,
    () => { const api = context.studio(), id = context.workbook().id; return api && id && !api.isDisposed && api.getWorkbookModel(id) ? [api.getWorkbookRevision(id), api.editor.history.captureSavepoint(id).generation,
      api.getWorkbookOutputPermissionGeneration(id), api.instanceSheetWatermarkGeneration, api.chartThemes.revision.value] : [] }], () => {
    // A queued content notification may describe the owner already captured
    // after saving this preview's settings. Recheck the actual source contract.
    if (owner && current(owner)) return
    generation++
    const studio = context.studio(), id = context.workbook().id
    if (!context.active() || studio && (studio.isDisposed || !id || !studio.getWorkbookModel(id))) { reset(); return }
    if (open.value || printing.value || outputPreparing.value) { error.value = '打印来源或权限已改变，请重新打开打印。'; cancel(true) }
    else if (gridOpen.value) {
      if (owner && (owner.userId !== context.userId() || owner.host.studio !== studio || owner.host.view.id !== id
        || studio && id && owner.output !== studio.getWorkbookOutputPermissionGeneration(id))) reset()
      else void refresh()
    }
  }, { flush: 'sync' })
  onScopeDispose(() => { disposed = true; generation++; reset() })
  return { open, gridOpen, gridVisible, pending, busy, printing, error, progress, settings, prepared, pages, currentPage, pageIndex, ignorePrintArea,
    setRangePending, rangesPending, dialogSession, gridSession, setIgnorePrintArea, update, run, confirm, cancel, afterClose, saveSettings, refresh }
}
