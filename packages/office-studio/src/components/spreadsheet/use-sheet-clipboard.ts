import { SheetCopyTypes, SheetPasteModes } from '../../domain/sheet-clipboard-modes.ts'
import { createPinia, getActivePinia, setActivePinia } from 'pinia'
import { computed, nextTick, onUnmounted, shallowRef, watch } from 'vue'
import { createBlankWorkbook, type CellRange, type SpreadsheetSheet } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { applyExcelWorkbookView, toExcelWorkbookView, type ExcelWorkbookView } from '../../services/excelViewAdapter.ts'
import { captureSheetClipboard, expandSheetClipboardRange } from '../../features/sheet-workbench/sheet-clipboard-data.ts'
import { parseSheetClipboardHtml, parseSheetClipboardText, sheetClipboardContent, sheetClipboardIdFromHtml } from '../../features/sheet-workbench/sheet-clipboard-content.ts'
import { useSheetClipboardStore } from '../../features/sheet-workbench/sheet-clipboard-store.ts'
import { sheetClipboardCapabilities, sheetClipboardCommandCapability, type SheetClipboardCapabilitiesInput,
  type SheetClipboardCapabilityWorkbook, type SheetClipboardPermissionEvaluator } from '../../features/sheet-workbench/sheet-clipboard-capabilities.ts'
import { normalizeSheetClipboardContentAliases, sheetClipboardUsesFiles } from '../../features/sheet-workbench/sheet-clipboard-input.ts'
import { parseSheetAddress } from '../../features/sheet-workbench/sheet-workbench.ts'
import { applySheetClipboardPastePlan, assertSheetClipboardWorkbookChangesEditable, cloneSheetClipboardWorkbookResources,
  createSheetClipboardPastePlan, equivalentSheetClipboardWorkbooks, resolveSheetClipboardCommand, SHEET_CLIPBOARD_WORKBOOK_RESOURCE_KEYS,
  sheetClipboardPasteMode } from '../../features/sheet-workbench/sheet-clipboard.ts'
import { requireSheetClipboardLinkSource } from '../../api/sheet-clipboard-commands.ts'
import { requireSheetClipboardCutSource } from '../../api/sheet-clipboard-cross-cut.ts'
import type { SheetClipboardCommandInput, SheetClipboardCopyResult, SheetClipboardLocation, SheetClipboardPasteResult,
  SheetClipboardSnapshot, SheetClipboardWorkbookResources } from '../../features/sheet-workbench/sheet-clipboard-types.ts'
import type { SheetClipboardPastePlan } from '../../features/sheet-workbench/sheet-clipboard-types.ts'
import type { SheetPasteMode } from '../../features/sheet-workbench/sheet-paste.ts'
import { captureSheetClipboardHost, type SheetClipboardHost, type SheetClipboardHostContext } from './sheet-clipboard-ui-host.ts'
import { sheetSystemClipboard, sheetSystemClipboardAvailable, type SheetSystemClipboard, type SheetSystemClipboardContent } from './sheet-system-clipboard.ts'
import { prepareSheetClipboardHtmlImages } from '../../features/sheet-images/sheet-image-html-preparation.ts'
import { captureSheetImageObjects, planPasteSheetImageObjects, sheetImageObjectClipboardContent, sheetImageObjectClipboardFromHtml, sheetImageObjectClipboardIdFromHtml, sheetImageObjectPasteRanges,
  type SheetImageObjectClipboard } from '../../features/sheet-images/sheet-image-object-clipboard.ts'
import { sheetClipboardObjectRange } from '../../features/sheet-workbench/sheet-clipboard-object-geometry.ts'
import { sheetImageClipboardBounds } from '../../features/sheet-images/sheet-image-clipboard.ts'
import { applySheetImagePlan, planSheetImageCommand, SHEET_IMAGE_COMMANDS } from '../../features/sheet-images/sheet-image-commands.ts'
import { canEditProtectedRanges, canEditWorksheetProtection, canViewProtectedRanges, canViewWorksheetProtection } from '../../features/sheet-protection/range-protection.ts'
import { useSheetRangeTask, sheetRangeArea, sheetPasteWorkArea, SHEET_RANGE_WORKER_THRESHOLD, type SheetRangeUiTask } from './use-sheet-range-task.ts'
import { planSheetRangeInWorker } from '../../features/sheet-workbench/sheet-range-worker-plan.ts'
import type { SheetRangeDetails } from '../../compute/sheet-range-protocol.ts'
import { ComputeError } from '../../compute/errors.ts'
import { measureSheetClipboardText } from '../../features/sheet-workbench/sheet-clipboard-text-measure.ts'
import { prepareSheetClipboardOle, sheetClipboardOleNeedsPreparation, sheetRangeHasOleClipboardDependencies } from '../../features/attachments/office-ole-clipboard-transport'
import { pasteSheetClipboardFiles } from '../../api/sheet-clipboard-events'

export interface SheetClipboardUiContext extends SheetClipboardHostContext {
  userId(): string
  finishEdit(): boolean
  prepareView(view: ExcelWorkbookView, previous: ExcelWorkbookView): ExcelWorkbookView | Promise<ExcelWorkbookView>
  prepareObjectView?(view: ExcelWorkbookView, previous: ExcelWorkbookView): ExcelWorkbookView
  applyView(view: ExcelWorkbookView): void
  selection(ranges: CellRange[]): void
  changed(options: { prepared: true; syncSelection?: boolean; current: () => boolean }): void
  focus(): void
  notify(value: { type: 'info' | 'warning' | 'error'; message: string }): void
  systemClipboard?: SheetSystemClipboard
  capabilitySelection?(): SheetClipboardCapabilitiesInput['selection']
  hidePasteOptions?: boolean | (() => boolean)
  exclusiveRange?(): boolean
  shapeTextEditing?(): boolean
  /** Chart pages host drawings; their hidden worksheet cells are not a paste target. */
  cellClipboardEnabled?(): boolean
  pasteDrawingContent?(content?: SheetSystemClipboardContent): Promise<boolean | undefined>
  permission?: SheetClipboardPermissionEvaluator
  selectedImageIds?(): readonly string[]
  selectImageIds?(ids: readonly string[]): void
  pasteImageFiles?(files: readonly File[], input: SheetClipboardCommandInput & { signal?: AbortSignal }): Promise<boolean>
  rangeTask?: SheetRangeUiTask
}

interface StandaloneRecentPaste {
  clipboard: SheetClipboardSnapshot
  target: SheetClipboardLocation
  ranges: CellRange[]
  mode: SheetPasteMode
  originalSheets: SpreadsheetSheet[]
  originalMetadata?: Record<string, unknown>
  metadataChanged: boolean
  originalResources?: SheetClipboardWorkbookResources
  originalStyles?: SheetClipboardHost['model']['styles']
  stylesChanged: boolean
  view: ExcelWorkbookView
  signature: string
}
interface SheetClipboardUiInput {
  mode?: string
  value?: string
  type?: string
  text?: string
  html?: string
  clipboardId?: string
}
let nextStandaloneClipboard = 0
const stalePaste = (): SheetClipboardPasteResult => ({ accepted: false, changed: false, ranges: [], issues: [], reason: 'stale-target' })
const drawingOnlyPaste = (): SheetClipboardPasteResult => ({ accepted: false, changed: false, ranges: [], issues: [], reason: 'empty-clipboard' })
const sameRange = (first: CellRange | undefined, second: CellRange | undefined): boolean => !!first && !!second
  && first.startRow === second.startRow && first.endRow === second.endRow && first.startCol === second.startCol && first.endCol === second.endCol
const nativeTextTarget = (event: Event): boolean => typeof Element !== 'undefined' && event.target instanceof Element
  && !!event.target.closest('input, textarea, [contenteditable]:not([contenteditable="false"])')
const resourceKeys = SHEET_CLIPBOARD_WORKBOOK_RESOURCE_KEYS

/** Browser events and Ribbon use the same domain commands. This controller owns no content undo stack. */
export function useSheetClipboard(context: SheetClipboardUiContext) {
  const standaloneUnitId = `sheet-clipboard-standalone-${++nextStandaloneClipboard}`
  const rangeTask = context.rangeTask ?? useSheetRangeTask(() => [context.studio(), context.workbook().id, context.sheetId(), context.active(), context.userId(), context.region()])
  let standaloneStore: ReturnType<typeof useSheetClipboardStore> | undefined
  let requestNumber = 0
  let pendingRead: number | undefined
  let imageRead: AbortController | undefined
  let imageWrite: AbortController | undefined
  let nativePasteWindow: Window | undefined
  let nativeValuesPending = false
  function clearNativePasteMode(): void {
    nativeValuesPending = false
    nativePasteWindow?.removeEventListener('keyup', clearNativePasteMode, true)
    nativePasteWindow?.removeEventListener('blur', clearNativePasteMode)
    nativePasteWindow = undefined
  }
  function invalidateClipboardRequest(): void {
    ++requestNumber
    pendingRead = undefined
    clearNativePasteMode()
    cancelImageRead()
  }
  const standaloneRecent = shallowRef<StandaloneRecentPaste>()
  const system = context.systemClipboard ?? sheetSystemClipboard
  function cancelImageRead(): void { imageRead?.abort(); imageRead = undefined; imageWrite?.abort(); imageWrite = undefined }
  async function writeClipboard(content: Parameters<SheetSystemClipboard['write']>[0], current: () => boolean): Promise<boolean> {
    imageWrite?.abort()
    const controller = new AbortController(); imageWrite = controller
    try { return await system.write(content, { signal: controller.signal, current }) }
    finally { if (imageWrite === controller) imageWrite = undefined }
  }
  async function prepareContent(host: SheetClipboardHost, content: SheetSystemClipboardContent | undefined, task: number): Promise<SheetSystemClipboardContent | undefined> {
    if (context.cellClipboardEnabled?.() === false) return content
    if (!content?.html || !/<img\b/i.test(content.html)) return content
    const token = sheetClipboardIdFromHtml(content.html)
    if (token && clipboardStore().getClipboard(token)) return content
    const imageToken = sheetImageObjectClipboardIdFromHtml(content.html)
    if (imageToken && (clipboardStore().getImageClipboard(imageToken) || sheetImageObjectClipboardFromHtml(content.html))) return content
    cancelImageRead()
    const controller = new AbortController()
    imageRead = controller; pendingRead = task
    try {
      const html = await prepareSheetClipboardHtmlImages(content.html, { signal: controller.signal, current: () => task === requestNumber && host.current() })
      return { ...content, html }
    } finally {
      if (imageRead === controller) imageRead = undefined
      if (pendingRead === task) pendingRead = undefined
    }
  }
  watch([() => context.active(), () => context.studio(), () => context.workbook().id, () => context.sheetId(), () => context.userId(), () => context.region()], invalidateClipboardRequest, { flush: 'sync' })
  watch(() => context.studio(), (studio, _previous, onCleanup) => {
    const listener = studio?.events.addEvent('LifeCycleChanged', event => { if (event.stage === 'disposed') invalidateClipboardRequest() })
    onCleanup(() => { listener?.dispose(); cancelImageRead() })
  }, { immediate: true, flush: 'sync' })
  onUnmounted(invalidateClipboardRequest)

  function clipboardStore() {
    const studio = context.studio()
    if (studio && context.workbook().id) return studio.sheetClipboard
    if (!standaloneStore) {
      const previousPinia = getActivePinia()
      try { standaloneStore = useSheetClipboardStore(createPinia()) }
      finally { setActivePinia(previousPinia) }
    }
    return standaloneStore
  }
  const capabilityWorkbook = computed<SheetClipboardCapabilityWorkbook>(() => {
    const view = context.workbook(), studio = context.studio()
    const model = studio && view.id ? studio.getWorkbookModel(view.id) : undefined
    if (model) return model
    return { id: view.id ?? standaloneUnitId, tables: view.tables, nativeProtection: view.nativeProtection ?? undefined, sheets: view.sheets.map(sheet => ({
      id: sheet.id, visible: sheet.visible, rowCount: sheet.rowCount, columnCount: sheet.columnCount,
      nativeProtection: sheet.nativeProtection ?? undefined, worksheetProtection: sheet.worksheetProtection, rangeProtectionRules: sheet.rangeProtectionRules,
      filteredRows: sheet.filteredRows, autoFilter: sheet.autoFilter,
      mergedRanges: (sheet.merges ?? []).flatMap(address => {
        const parsed = parseSheetAddress(address, { rowCount: 1_048_576, columnCount: 16_384 })
        return parsed ? [{ startRow: parsed.range.startRow, endRow: parsed.range.endRow, startCol: parsed.range.startColumn, endCol: parsed.range.endColumn }] : []
      }),
    })) }
  })
  const imageCapabilities = computed(() => {
    const focusedIds = context.selectedImageIds?.() ?? [], imageClipboard = clipboardStore().imageClipboard
    if (!focusedIds.length && !imageClipboard) return {}
    const view = context.workbook(), studio = context.studio()
    const model = studio && view.id ? studio.getWorkbookModel(view.id) : applyExcelWorkbookView({ ...createBlankWorkbook(), id: view.id ?? standaloneUnitId }, view)
    const sheet = model?.sheets.find(sheet => sheet.id === context.sheetId()), selected = context.range()
    if (!model || !sheet) return {}
    return { imageClipboard, focusedImageRanges: (sheet.images ?? []).filter(image => focusedIds.includes(image.id))
      .map(image => sheetClipboardObjectRange(model, sheet.id, sheetImageClipboardBounds(model, sheet, image))),
      imagePasteRanges: imageClipboard && selected ? sheetImageObjectPasteRanges(model, sheet, selected, imageClipboard) : undefined }
  })
  function linkSourceAllowed(snapshot?: SheetClipboardSnapshot): boolean {
    if (!snapshot?.source || snapshot.copyType !== SheetCopyTypes.Copy || snapshot.formulaOnly || snapshot.externalFormat || clipboardStore().clipboard?.id !== snapshot.id) return false
    const studio = context.studio(), unitId = capabilityWorkbook.value.id
    if (studio && unitId) {
      try { requireSheetClipboardLinkSource(studio, unitId, snapshot); return true } catch { return false }
    }
    return snapshot.source.unitId === unitId && capabilityWorkbook.value.sheets.some(sheet => sheet.id === snapshot.source!.sheetId
      && canViewWorksheetProtection(sheet, context.userId()) && canViewProtectedRanges(sheet, [snapshot.source!.range], context.userId()))
  }
  function capabilityInput(clipboard: SheetClipboardSnapshot | undefined, systemClipboardAvailable: boolean,
    target?: SheetClipboardLocation, originalSheets?: readonly SpreadsheetSheet[], previousPasteMode?: SheetPasteMode): SheetClipboardCapabilitiesInput {
    const selected = context.range(), workbook = capabilityWorkbook.value
    const originals = new Map(originalSheets?.map(sheet => [sheet.id, sheet]))
    // Optional paste plans against the original geometry but must keep today's protection rules.
    const projected = originalSheets ? { ...workbook, sheets: workbook.sheets.map(sheet => {
      const original = originals.get(sheet.id)
      return original ? { ...sheet, mergedRanges: original.mergedRanges, autoFilter: original.autoFilter, filteredRows: original.autoFilter?.filteredRows } : sheet
    }) } : workbook
    let cutSourceAllowed = false
    const studio = context.studio()
    if (studio && workbook.id && clipboard?.copyType === SheetCopyTypes.Cut && clipboard.source?.unitId !== workbook.id) {
      try { requireSheetClipboardCutSource(studio, workbook.id, clipboard); cutSourceAllowed = true } catch { /* command remains authoritative */ }
    }
    return { workbook: projected, sheetId: target?.sheetId ?? context.sheetId(),
      selection: target ? { ranges: [target.range] } : context.capabilitySelection?.() ?? { ranges: selected ? [selected] : [] },
      userId: context.userId(), clipboard, systemClipboardAvailable, active: context.active(), editing: context.editing(),
      ...(clipboard ? {} : imageCapabilities.value),
      exclusiveRange: context.exclusiveRange?.(), shapeTextEditing: context.shapeTextEditing?.(), permission: context.permission,
      previousPasteMode, asyncRangeTasks: true, linkSourceAllowed: linkSourceAllowed(clipboard), cutSourceAllowed }
  }
  const capabilities = computed(() => {
    const result = sheetClipboardCapabilities(capabilityInput(clipboardStore().clipboard, sheetSystemClipboardAvailable(system)))
    if (context.cellClipboardEnabled?.() !== false) return result
    const denied = { hidden: false, disabled: true, reason: '图表工作表只接受绘图对象。' }
    const objects = !!clipboardStore().imageClipboard
    return { ...result, copy: context.selectedImageIds?.().length ? result.copy : denied,
      cut: context.selectedImageIds?.().length ? result.cut : denied, copySpecial: denied, copyFormulas: denied, pasteSpecial: denied,
      paste: { all: objects ? result.paste.all : denied, exceptBorders: objects ? result.paste.exceptBorders : denied,
        values: denied, formulas: denied, formats: denied, columnWidths: denied, comments: denied, link: denied }, ribbonPaste: objects ? result.paste.all : denied }
  })
  const recentPaste = () => context.studio() && context.workbook().id ? clipboardStore().recentPaste : standaloneRecent.value
  const pasteOptionsCapabilities = computed(() => {
    const recent = recentPaste()
    if (!recent || recent.target.unitId !== (context.workbook().id ?? standaloneUnitId) || recent.target.sheetId !== context.sheetId()) return undefined
    return recent ? sheetClipboardCapabilities(capabilityInput(recent.clipboard, false, recent.target, recent.originalSheets, recent.mode)) : undefined
  })
  const copyRange = computed(() => {
    if (context.cellClipboardEnabled?.() === false) return undefined
    const mark = clipboardStore().copyMark
    return context.active() && !context.editing() && mark?.unitId === (context.workbook().id ?? standaloneUnitId)
      && mark.sheetId === context.sheetId() ? cloneModel(mark.range) : undefined
  })
  const pasteOptions = computed(() => {
    if (context.cellClipboardEnabled?.() === false) return undefined
    if (typeof context.hidePasteOptions === 'function' ? context.hidePasteOptions() : context.hidePasteOptions) return undefined
    if (!context.active() || context.editing()) return undefined
    const studio = context.studio(), unitId = context.workbook().id ?? standaloneUnitId
    const recent = studio && context.workbook().id ? studio.sheetClipboard.recentPaste : standaloneRecent.value
    if (!recent || recent.target.unitId !== unitId || recent.target.sheetId !== context.sheetId()) return undefined
    if (studio && context.workbook().id) {
      const actual = studio.sheetClipboard.recentPaste
      if (!actual || studio.getWorkbookRevision(unitId) !== actual.contentRevision
        || !studio.editor.history.canAmend(unitId, actual.savepoint)) return undefined
    } else {
      const actual = standaloneRecent.value
      if (!actual || actual.view !== context.workbook() || actual.signature !== JSON.stringify(context.workbook())) return undefined
    }
    const range = recent.ranges.at(-1)
    return range ? { range: cloneModel(range), mode: recent.mode, clipboardId: recent.clipboard.id } : undefined
  })

  function begin(): SheetClipboardHost | undefined {
    const owner = context.studio(), unitId = context.workbook().id, sheetId = context.sheetId()
    if (!context.active() || context.shapeTextEditing?.() || !context.finishEdit() || context.studio() !== owner
      || context.workbook().id !== unitId || context.sheetId() !== sheetId) return undefined
    return captureSheetClipboardHost(context, standaloneUnitId)
  }
  function report(result: SheetClipboardPasteResult): void {
    const issue = result.issues.find(item => item.severity === 'stop') ?? result.issues[0]
    if (issue) context.notify({ type: issue.severity === 'stop' ? 'error' : issue.severity === 'warning' ? 'warning' : 'info', message: `${issue.title}：${issue.message}` })
    else if (!result.accepted && result.reason) {
      const messages = {
        'empty-clipboard': '剪贴板中没有可粘贴的文本或表格内容。',
        'stale-target': '粘贴目标已更改，本次粘贴已停止。',
        'stale-source': '剪切源内容已更改，请重新剪切。',
        'stale-paste': '上次粘贴之后内容已更改，不能切换其粘贴方式。',
        'cross-workbook-cut': '跨工作簿剪切请使用普通粘贴，并保持源工作簿打开。',
        validation: '目标区域的数据验证拒绝了粘贴。',
      }
      context.notify({ type: 'warning', message: messages[result.reason] })
    }
  }
  function focusWhenCurrent(host: SheetClipboardHost, current: () => boolean, task: number): void {
    void nextTick(() => { if (task === requestNumber && host.focusUnchanged() && current()) context.focus() })
  }
  function assertUiPermission(host: SheetClipboardHost, commandId: string, snapshot?: SheetClipboardSnapshot, mode?: SheetPasteMode,
    target?: SheetClipboardLocation, originalSheets?: readonly SpreadsheetSheet[], previousPasteMode?: SheetPasteMode,
    imageClipboard?: SheetImageObjectClipboard): void {
    if (!context.permission) return
    const input = capabilityInput(snapshot, false, target ?? { unitId: host.unitId, sheetId: host.sheetId, range: host.range }, originalSheets, previousPasteMode)
    // Portable HTML remains a real image source after its originating Studio closes.
    // Evaluate the decoded source and exact target instead of requiring an internal cache entry.
    if (imageClipboard) { input.imageClipboard = imageClipboard; input.imagePasteRanges = [target?.range ?? host.range] }
    const entry = sheetClipboardCommandCapability(sheetClipboardCapabilities(input), commandId, mode)
    if (entry?.disabled) throw new Error(entry.reason ?? '当前用户没有执行此剪贴板操作的权限。')
  }
  function copy(host: SheetClipboardHost, commandId: string, formulaOnly: boolean, cut: boolean): SheetClipboardCopyResult {
    if (!host.current()) return { accepted: false, plain: '', html: '' }
    if (context.cellClipboardEnabled?.() === false && (formulaOnly || !context.selectedImageIds?.().length)) return { accepted: false, plain: '', html: '' }
    assertUiPermission(host, commandId)
    if (!host.current()) return { accepted: false, plain: '', html: '' }
    const imageIds = !formulaOnly ? context.selectedImageIds?.() : undefined
    if (imageIds?.length) {
      const ranges = (host.sheet.images ?? []).filter(image => imageIds.includes(image.id))
        .map(image => sheetClipboardObjectRange(host.model, host.sheetId, sheetImageClipboardBounds(host.model, host.sheet, image)))
      assertObjectPermissions(host, commandId, ranges, cut)
    }
    if (host.studio) {
      const result = host.studio.executeCommandSync<SheetClipboardCommandInput, SheetClipboardCopyResult>(commandId, { ...host.request,
        ...(imageIds?.length ? { imageIds } : {}) })
      if (result.changed) {
        publishStudio(host, { accepted: result.accepted, changed: true, ranges: [], issues: [] }, requestNumber)
        context.selectImageIds?.([])
      }
      return result
    }
    if (imageIds?.length) {
      const snapshot = captureSheetImageObjects(host.model, host.sheet, imageIds, context.userId(), cut ? 'cut' : 'copy')
      const ranges = snapshot.entries.map(entry => sheetClipboardObjectRange(host.model, host.sheetId, entry.bounds))
      assertObjectPermissions(host, commandId, ranges, cut)
      const content = sheetImageObjectClipboardContent(snapshot)
      if (cut) {
        const candidate = cloneModel(host.model), sheet = candidate.sheets.find(sheet => sheet.id === host.sheetId)!
        const plan = planSheetImageCommand(sheet, SHEET_IMAGE_COMMANDS.remove, { imageIds }, { row: host.range.startRow, column: host.range.startCol })
        applySheetImagePlan(sheet, plan)
        if (!publishStandaloneObjects(host, candidate, requestNumber)) return { accepted: false, plain: '', html: '' }
        context.selectImageIds?.([])
      }
      clipboardStore().setImageClipboard(snapshot); standaloneRecent.value = undefined
      return { accepted: true, changed: cut, imageClipboard: snapshot, ...content }
    }
    const snapshot = captureSheetClipboard(host.model, { unitId: host.unitId, sheetId: host.sheetId, range: host.range },
      { copyType: cut ? 'cut' : 'copy', formulaOnly, userId: context.userId() })
    const content = sheetClipboardContent(snapshot)
    if (!host.current()) return { accepted: false, plain: '', html: '' }
    clipboardStore().setClipboard(snapshot); standaloneRecent.value = undefined
    return { accepted: true, clipboard: snapshot, ...content }
  }
  function largeCopy(host: SheetClipboardHost, formulaOnly = false): boolean {
    return !(formulaOnly ? [] : context.selectedImageIds?.())?.length && sheetRangeArea(expandSheetClipboardRange(host.sheet, host.range)) > SHEET_RANGE_WORKER_THRESHOLD
  }
  function asynchronousCopy(host: SheetClipboardHost, formulaOnly = false): boolean {
    return largeCopy(host, formulaOnly) || !formulaOnly && !context.selectedImageIds?.().length
      && sheetRangeHasOleClipboardDependencies(host.model, host.sheet, expandSheetClipboardRange(host.sheet, host.range))
  }
  async function copyAsync(host: SheetClipboardHost, commandId: string, formulaOnly: boolean, cut: boolean, task: number): Promise<SheetClipboardCopyResult> {
    if (context.cellClipboardEnabled?.() === false && (formulaOnly || !context.selectedImageIds?.().length)) return { accepted: false, plain: '', html: '' }
    if (!asynchronousCopy(host, formulaOnly)) return copy(host, commandId, formulaOnly, cut)
    assertUiPermission(host, commandId)
    if (host.studio) return rangeTask.run(cut ? '剪切区域' : '复制区域', options => host.studio!.executeCommand<SheetClipboardCommandInput, SheetClipboardCopyResult>(
      `${commandId}-async`, { ...host.request, ...options }))
    const store = clipboardStore(), generation = store.clipboardGeneration, userId = context.userId(), region = context.region()
    const assertCurrent = () => { if (task !== requestNumber || !host.current() || store.clipboardGeneration !== generation
      || context.userId() !== userId || context.region() !== region) throw new ComputeError('COMPUTE_STALE_RESULT', '复制宿主或剪贴板已更改') }
    const outcome = largeCopy(host, formulaOnly) ? await rangeTask.run(cut ? '剪切区域' : '复制区域', options => planSheetRangeInWorker(host.model,
      { operation: 'copy', target: { unitId: host.unitId, sheetId: host.sheetId, range: host.range }, id: crypto.randomUUID(),
        copyType: cut ? 'cut' : 'copy', formulaOnly, historyGeneration: host.historyGeneration ?? 1 },
      { ...options, compute: rangeTask.compute, revision: host.revision ?? 0, userId, region, assertCurrent,
        visitedCells: sheetRangeArea(expandSheetClipboardRange(host.sheet, host.range)), maxNewCells: 0 })) : undefined
    assertCurrent()
    if (outcome && (!outcome.clipboard || !outcome.details.copy)) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '复制结果缺少作者快照')
    const snapshot = outcome?.clipboard ?? captureSheetClipboard(host.model, { unitId: host.unitId, sheetId: host.sheetId, range: host.range },
      { copyType: cut ? 'cut' : 'copy', formulaOnly, userId })
    let content = outcome?.details.copy ?? sheetClipboardContent(snapshot)
    if (sheetClipboardOleNeedsPreparation(snapshot)) {
      await prepareSheetClipboardOle(snapshot, undefined, undefined, assertCurrent)
      assertCurrent(); content = sheetClipboardContent(snapshot)
    }
    assertUiPermission(host, commandId)
    assertCurrent(); store.setClipboard(snapshot); standaloneRecent.value = undefined
    return { accepted: true, clipboard: snapshot, plain: content.plain, html: content.html }
  }
  function assertObjectPermissions(host: SheetClipboardHost, commandId: string, ranges: readonly CellRange[], edit: boolean,
    imageClipboard?: SheetImageObjectClipboard): void {
    if (!canViewWorksheetProtection(host.sheet, context.userId()) || !canViewProtectedRanges(host.sheet, ranges, context.userId())) throw new Error('没有读取目标图片的权限。')
    if (edit && (!canEditWorksheetProtection(host.sheet, context.userId()) || !canEditProtectedRanges(host.sheet, ranges, context.userId()))) throw new Error('没有编辑目标图片的权限。')
    for (const range of ranges) assertUiPermission(host, commandId, undefined, undefined,
      { unitId: host.unitId, sheetId: host.sheetId, range }, undefined, undefined, imageClipboard)
  }
  function publishStandaloneObjects(host: SheetClipboardHost, model: SheetClipboardHost['model'], task: number): boolean {
    // Floating image containers do not change cell formulas. Keep native copy/cut
    // event publication synchronous; cell paste waits for the full candidate below.
    const view = toExcelWorkbookView(model), next = context.prepareObjectView?.(view, cloneModel(host.view)) ?? view
    if (!host.current() || task !== requestNumber) return false
    if (host.view.id === undefined) delete next.id
    else next.id = host.view.id
    const signature = JSON.stringify(next)
    context.applyView(next)
    const published = context.workbook(), current = () => task === requestNumber && host.sameTarget()
      && context.workbook() === published && JSON.stringify(published) === signature
    if (current()) context.changed({ prepared: true, syncSelection: false, current })
    return true
  }
  function copyCurrent(host: SheetClipboardHost, result: SheetClipboardCopyResult, task: number): boolean {
    if (task !== requestNumber || !host.sameTarget()) return false
    if (!result.changed) return host.current()
    if (host.studio) return host.studio.getWorkbookRevision(host.unitId) === host.revision! + 1
      && host.studio.editor.history.captureSavepoint(host.unitId).generation === host.historyGeneration
    return !!result.imageClipboard && clipboardStore().imageClipboard?.id === result.imageClipboard.id
  }
  function imageSource(content: SheetSystemClipboardContent | undefined, clipboardId?: string): SheetImageObjectClipboard | undefined {
    if (content === undefined) return clipboardStore().getImageClipboard(clipboardId)
    const token = content.html ? sheetImageObjectClipboardIdFromHtml(content.html) : undefined
    return token && (clipboardId === undefined || token === clipboardId)
      ? clipboardStore().getImageClipboard(token) ?? sheetImageObjectClipboardFromHtml(content.html!) : undefined
  }
  async function pasteFiles(host: SheetClipboardHost, files: readonly File[], task: number,
    content: SheetSystemClipboardContent): Promise<SheetClipboardPasteResult> {
    if (!host.current() || task !== requestNumber) return stalePaste()
    if (context.cellClipboardEnabled?.() === false) return drawingOnlyPaste()
    const paste = context.pasteImageFiles
    if (!paste) throw new Error('当前宿主没有注册图片文件粘贴接口。')
    const userId = context.userId(), navigation = host.studio?.workbenchNavigationGeneration, capturedFiles = [...files]
    const controller = new AbortController()
    imageRead = controller; pendingRead = task
    const assertCurrent = () => {
      if (controller.signal.aborted) throw new ComputeError('COMPUTE_CANCELLED', '图片粘贴已取消。')
      if (!host.current() || task !== requestNumber || context.userId() !== userId
        || host.studio?.workbenchNavigationGeneration !== navigation) {
        throw new ComputeError('COMPUTE_STALE_RESULT', '图片粘贴宿主、内容或用户已更改。')
      }
    }
    try {
      const apply = () => { assertCurrent(); return paste(capturedFiles, { ...host.request, signal: controller.signal }) }
      const changed = host.studio ? await pasteSheetClipboardFiles(host.studio,
        { unitId: host.unitId, sheetId: host.sheetId, range: host.range },
        { text: content.text, html: content.html }, assertCurrent, apply) : await apply()
      return { accepted: changed, changed, ranges: [], issues: [] }
    } finally {
      if (imageRead === controller) imageRead = undefined
      if (pendingRead === task) pendingRead = undefined
    }
  }
  function source(content: SheetSystemClipboardContent | undefined, clipboardId?: string): SheetClipboardSnapshot | undefined {
    const store = clipboardStore()
    if (content === undefined) return store.getClipboard(clipboardId)
    const cached = content.html ? store.getClipboard(sheetClipboardIdFromHtml(content.html)) : undefined
    // Only an actual matching HTML token authorizes using the complete internal model.
    if (cached && content.html && sheetClipboardIdFromHtml(content.html) === cached.id
      && (clipboardId === undefined || clipboardId === cached.id)) return cached
    return content.html ? parseSheetClipboardHtml(content.html, clipboardId, context.region()) ?? parseSheetClipboardText(content.text ?? '')
      : parseSheetClipboardText(content.text ?? '')
  }
  function publishStudio(host: SheetClipboardHost, result: SheetClipboardPasteResult, task: number): void {
    const studio = host.studio
    if (!studio || !result.accepted) return
    if (!result.changed && !host.current()) return
    const expectedRevision = host.revision! + (result.changed ? 1 : 0)
    const model = studio.getWorkbookModel(host.unitId)
    if (!model) return
    const current = () => host.sameTarget() && task === requestNumber && studio.getWorkbookModel(host.unitId) === model
      && studio.getWorkbookRevision(host.unitId) === expectedRevision
      && studio.editor.history.captureSavepoint(host.unitId).generation === host.historyGeneration
    if (!current()) return
    if (result.changed) {
      const next = toExcelWorkbookView(model)
      if (!current()) return
      const expectedView = JSON.stringify(next)
      context.applyView(next)
      if (!current() || JSON.stringify(context.workbook()) !== expectedView) return
      const published = context.workbook()
      context.changed({ prepared: true, syncSelection: false,
        current: () => current() && context.workbook() === published && JSON.stringify(context.workbook()) === expectedView })
      if (!current() || context.workbook() !== published || JSON.stringify(context.workbook()) !== expectedView) return
    }
    if (!current()) return
    const pastedRange = result.ranges.at(-1)
    if (sameRange(context.range(), pastedRange)) {
      const selection = JSON.stringify(context.range()), published = context.workbook(), signature = JSON.stringify(published)
      focusWhenCurrent(host, () => current() && context.workbook() === published && JSON.stringify(context.workbook()) === signature
        && JSON.stringify(context.range()) === selection, task)
    }
  }
  async function pasteStandalone(host: SheetClipboardHost, snapshot: SheetClipboardSnapshot | string | undefined, mode: SheetPasteMode,
    task: number, recent?: StandaloneRecentPaste): Promise<SheetClipboardPasteResult> {
    if (mode === SheetPasteModes.Link && typeof snapshot !== 'string' && linkSourceAllowed(snapshot)) snapshot = clipboardStore().getClipboard(snapshot!.id)
    else if (mode === SheetPasteModes.Link) snapshot = undefined
    if (!snapshot) return { accepted: false, changed: false, ranges: [], issues: [], reason: 'empty-clipboard' }
    if (task !== requestNumber || !host.current()) return stalePaste()
    let model = cloneModel(host.model)
    if (recent) {
      const originals = new Map(recent.originalSheets.map(sheet => [sheet.id, cloneModel(sheet)]))
      model.sheets = model.sheets.map(sheet => originals.get(sheet.id) ?? sheet)
      if (recent.metadataChanged) {
        if (recent.originalMetadata === undefined) delete model.metadata
        else model.metadata = cloneModel(recent.originalMetadata)
      }
      if (recent.originalResources) for (const key of resourceKeys) {
        const value = recent.originalResources[key]
        if (value === undefined) delete model[key]
        else Object.assign(model, { [key]: cloneModel(value) })
      }
      if (recent.stylesChanged) {
        if (recent.originalStyles === undefined) delete model.styles
        else model.styles = cloneModel(recent.originalStyles)
      }
    }
    if (typeof snapshot !== 'string' && snapshot.formulaOnly && mode === SheetPasteModes.All) mode = 'formulas'
    const target = recent?.target ?? { unitId: host.unitId, sheetId: host.sheetId, range: host.range }
    const originalModel = model
    const baselineStyles = originalModel.styles === undefined ? undefined : cloneModel(originalModel.styles)
    const originalStyles = recent ? recent.originalStyles : baselineStyles
    let workerPaste: SheetRangeDetails['paste'] = undefined
    let preparedView: ExcelWorkbookView | undefined
    let plan: SheetClipboardPastePlan
    if (typeof snapshot === 'string' || sheetPasteWorkArea(target.range, snapshot.rows.length, snapshot.columns.length) > SHEET_RANGE_WORKER_THRESHOLD) {
      const generation = clipboardStore().clipboardGeneration, userId = context.userId(), region = context.region()
      const projected = Math.max(target.range.endRow - target.range.startRow + 1, typeof snapshot === 'string' ? 1 : snapshot.rows.length)
        * Math.max(target.range.endCol - target.range.startCol + 1, typeof snapshot === 'string' ? 1 : snapshot.columns.length)
      const assertCurrent = () => { if (task !== requestNumber || !host.current() || clipboardStore().clipboardGeneration !== generation
        || context.userId() !== userId || context.region() !== region) throw new ComputeError('COMPUTE_STALE_RESULT', '粘贴宿主或剪贴板已更改') }
      const outcome = await rangeTask.run('粘贴区域', async options => {
        const outcome = await planSheetRangeInWorker(model, { operation: 'paste', target, mode,
        sourceHistoryGeneration: host.historyGeneration ?? 1, validateRestoration: !!recent },
      { ...options, compute: rangeTask.compute, revision: host.revision ?? 0, userId, region, visitedCells: projected, maxNewCells: projected,
        assertCurrent }, snapshot, recent ? host.model : undefined)
        if (outcome.details.paste?.result.accepted && outcome.details.paste.result.changed) {
          preparedView = await context.prepareView(toExcelWorkbookView(outcome.workbook), cloneModel(host.view))
          if (options.signal?.aborted) throw new ComputeError('COMPUTE_CANCELLED', '粘贴操作已取消')
          assertCurrent()
          const copied = typeof snapshot === 'string' ? outcome.clipboard : snapshot
          if (copied) assertUiPermission(host, 'sheet.command.paste', copied, mode, target, recent?.originalSheets, recent?.mode)
        }
        return outcome
      })
      workerPaste = outcome.details.paste; model = outcome.workbook
      if (!workerPaste) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '粘贴结果缺少作者候选')
      if (typeof snapshot === 'string') { if (!outcome.clipboard) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '文本粘贴缺少源快照'); snapshot = outcome.clipboard }
      plan = { result: workerPaste.result, sheetChanges: model.sheets.filter(sheet => workerPaste!.originalSheetIds.includes(sheet.id)),
        metadataChanged: workerPaste.metadataChanged, workbookResources: workerPaste.resourcesChanged ? cloneSheetClipboardWorkbookResources(model, true) : undefined }
    } else plan = createSheetClipboardPastePlan(model, target, snapshot, mode, { userId: context.userId(), region: context.region() })
    if (!plan.result.accepted) return plan.result
    const originalSheets = new Map((recent?.originalSheets ?? []).map(sheet => [sheet.id, cloneModel(sheet)]))
    for (const sheet of originalModel.sheets) if (!originalSheets.has(sheet.id) && plan.sheetChanges.some(changed => changed.id === sheet.id)) {
      originalSheets.set(sheet.id, cloneModel(sheet))
    }
    const metadata = recent ? recent.originalMetadata : originalModel.metadata
    const originalMetadata = metadata === undefined ? undefined : cloneModel(metadata)
    const originalResources = recent?.originalResources ?? (plan.workbookResources ? cloneSheetClipboardWorkbookResources(originalModel, true) : undefined)
    if (!workerPaste) applySheetClipboardPastePlan(model, plan)
    if (recent && !workerPaste) assertSheetClipboardWorkbookChangesEditable(host.model, model, context.userId())
    // Optional paste can restore the original content even when its new plan changes no original cell.
    const result = { ...plan.result, changed: workerPaste ? workerPaste.result.changed : !equivalentSheetClipboardWorkbooks(host.model, model) }
    const stylesChanged = !!recent?.stylesChanged || (workerPaste ? workerPaste.stylesChanged : JSON.stringify(baselineStyles) !== JSON.stringify(model.styles))
    if (!result.changed) {
      if (recent && host.current() && task === requestNumber) standaloneRecent.value = { ...recent, ranges: cloneModel(result.ranges), mode }
      if (host.current() && task === requestNumber) clipboardStore().consumeCut(snapshot.id)
      if (sameRange(context.range(), result.ranges.at(-1))) focusWhenCurrent(host, () => host.current() && host.selectionUnchanged(), task)
      return result
    }
    const next = preparedView ?? await context.prepareView(toExcelWorkbookView(model), cloneModel(host.view))
    if (!host.current() || task !== requestNumber) return stalePaste()
    if (host.view.id === undefined) delete next.id
    else next.id = host.view.id
    const preparedSignature = JSON.stringify(next)
    context.applyView(next)
    const published = context.workbook()
    const current = () => host.sameTarget() && task === requestNumber && context.workbook() === published
      && JSON.stringify(context.workbook()) === preparedSignature
    if (!current()) return result
    if (host.selectionUnchanged()) context.selection(result.ranges)
    if (!current()) return result
    context.changed({ prepared: true, current })
    if (current()) {
      clipboardStore().consumeCut(snapshot.id)
      standaloneRecent.value = { clipboard: cloneModel(snapshot), target: cloneModel(target), ranges: cloneModel(result.ranges),
        mode, originalSheets: [...originalSheets.values()], originalMetadata, metadataChanged: !!recent?.metadataChanged || plan.metadataChanged,
        originalResources, originalStyles, stylesChanged,
        view: context.workbook(), signature: JSON.stringify(context.workbook()) }
      if (sameRange(context.range(), result.ranges.at(-1))) {
        const selection = JSON.stringify(context.range())
        focusWhenCurrent(host, () => current() && JSON.stringify(context.range()) === selection, task)
      }
    }
    return result
  }
  async function paste(host: SheetClipboardHost, commandId: string, mode: SheetPasteMode, task: number,
    content?: SheetSystemClipboardContent, clipboardId?: string, value?: string, explicitClipboardId?: string,
    type?: SheetClipboardCommandInput['type']): Promise<SheetClipboardPasteResult> {
    if (!host.current() || task !== requestNumber) return stalePaste()
    if (mode === SheetPasteModes.All) {
      const drawing = await context.pasteDrawingContent?.(content)
      if (drawing !== undefined) return { accepted: drawing, changed: drawing, ranges: [], issues: [] }
      if (!host.current() || task !== requestNumber) return stalePaste()
    }
    const objectClipboard = imageSource(content, content === undefined ? clipboardId : explicitClipboardId)
    if (objectClipboard) {
      if (mode !== SheetPasteModes.All && mode !== SheetPasteModes.ExceptBorders) return { accepted: false, changed: false, ranges: [], issues: [], reason: 'empty-clipboard' }
      if (objectClipboard.source.userId !== context.userId()) throw new Error('图片剪贴板属于其他用户。')
      if (!host.studio && objectClipboard.source.unitId === host.unitId) {
        const sourceSheet = host.model.sheets.find(sheet => sheet.id === objectClipboard.source.sheetId)
        if (sourceSheet) {
          const ranges = objectClipboard.entries.map(entry => {
            const image = sourceSheet.images?.find(image => image.id === entry.image.id)
            return sheetClipboardObjectRange(host.model, sourceSheet.id, image ? sheetImageClipboardBounds(host.model, sourceSheet, image) : entry.bounds)
          })
          if (!canViewWorksheetProtection(sourceSheet, context.userId()) || !canViewProtectedRanges(sourceSheet, ranges, context.userId())) throw new Error('没有读取图片剪贴板来源的权限。')
          for (const point of ['view', 'copy'] as const) {
            const permission = context.permission?.({ point, phase: 'source', workbook: host.model, sheet: sourceSheet,
              unitId: host.unitId, sheetId: sourceSheet.id, ranges, userId: context.userId() })
            if (permission === false || permission && typeof permission === 'object' && !permission.allowed) throw new Error(typeof permission === 'object' && permission.reason || '没有读取图片剪贴板来源的权限。')
          }
        }
      }
      const plan = planPasteSheetImageObjects(host.model, host.sheet, host.range, objectClipboard)
      assertObjectPermissions(host, commandId, plan.ranges, true, objectClipboard)
      if (!host.current() || task !== requestNumber) return stalePaste()
      let result: SheetClipboardPasteResult
      if (host.studio) {
        result = host.studio.executeCommandSync<SheetClipboardCommandInput, SheetClipboardPasteResult>('sheet.command.paste', {
          ...host.request, mode, clipboardId: objectClipboard.id, ...(content === undefined ? {} : { html: content.html, text: content.text }),
        })
        publishStudio(host, result, task)
      } else {
        if (objectClipboard.source.userId !== context.userId()) throw new Error('图片剪贴板属于其他用户。')
        const candidate = cloneModel(host.model), sheet = candidate.sheets.find(sheet => sheet.id === host.sheetId)!
        const imagePlan = planSheetImageCommand(sheet, SHEET_IMAGE_COMMANDS.insertPrepared, { images: plan.images }, { row: host.range.startRow, column: host.range.startCol })
        applySheetImagePlan(sheet, imagePlan)
        for (const range of plan.ranges) {
          if (sheet.rowCount !== undefined) sheet.rowCount = Math.max(sheet.rowCount, range.endRow + 1)
          if (sheet.columnCount !== undefined) sheet.columnCount = Math.max(sheet.columnCount, range.endCol + 1)
        }
        const changed = publishStandaloneObjects(host, candidate, task)
        result = { accepted: changed, changed, ranges: plan.ranges, issues: [], imageIds: changed ? plan.images.map(image => image.id) : [] }
      }
      if (result.changed && host.sameTarget() && task === requestNumber) context.selectImageIds?.(result.imageIds ?? [])
      return result
    }
    if (context.cellClipboardEnabled?.() === false) return drawingOnlyPaste()
    const textSize = content?.text && !content.html ? await measureSheetClipboardText(content.text,
      () => { if (!host.current() || task !== requestNumber) throw new ComputeError('COMPUTE_STALE_RESULT', '粘贴宿主已更改') }) : undefined
    const largeText = !!textSize && textSize.rows * textSize.columns > SHEET_RANGE_WORKER_THRESHOLD
    const textPreview: SheetClipboardSnapshot | undefined = largeText ? { version: 1, id: 'text-preview', copyType: SheetCopyTypes.Copy, formulaOnly: false,
      rows: Array.from({ length: textSize!.rows }, (_, index) => index), columns: Array.from({ length: textSize!.columns }, (_, index) => index),
      cells: {}, merges: [], columnWidths: Array.from({ length: textSize!.columns }, () => 96), externalFormat: 'text' } : undefined
    if (context.permission) {
      const snapshot = textPreview ?? source(content, content === undefined ? clipboardId : explicitClipboardId)
      if (snapshot) assertUiPermission(host, commandId, snapshot, mode)
      if (!host.current() || task !== requestNumber) return stalePaste()
    }
    if (host.studio) {
      const requestClipboardId = content === undefined ? clipboardId : explicitClipboardId
      const request: SheetClipboardCommandInput = { ...host.request, mode,
        ...(content === undefined ? {} : { text: content.text ?? '', html: content.html ?? '' }),
        ...(requestClipboardId ? { clipboardId: requestClipboardId } : {}), ...(value ? { value } : {}), ...(type ? { type } : {}) }
      const cached = content?.html ? clipboardStore().getClipboard(sheetClipboardIdFromHtml(content.html)) : content === undefined ? clipboardStore().getClipboard(requestClipboardId) : undefined
      const large = largeText || sheetPasteWorkArea(host.range, cached?.rows.length ?? textSize?.rows ?? 1, cached?.columns.length ?? textSize?.columns ?? 1) > SHEET_RANGE_WORKER_THRESHOLD
      const result = large ? await rangeTask.run('粘贴区域', options => host.studio!.executeCommand<SheetClipboardCommandInput, SheetClipboardPasteResult>(`${commandId}-async`, { ...request, ...options }))
        : host.studio.executeCommandSync<SheetClipboardCommandInput, SheetClipboardPasteResult>(commandId, request)
      publishStudio(host, result, task)
      return result
    }
    return pasteStandalone(host, largeText ? content!.text! : source(content, content === undefined ? clipboardId : explicitClipboardId), mode, task)
  }
  function cancelCopyMark(): boolean {
    clearNativePasteMode()
    rangeTask.cancel()
    cancelImageRead()
    const task = ++requestNumber
    pendingRead = undefined; standaloneRecent.value = undefined
    const studio = context.studio(), view = context.workbook(), unitId = view.id, sheetId = context.sheetId()
    try {
      if (studio && unitId) {
        const accepted = studio.executeCommandSync<SheetClipboardCommandInput, boolean>('sheet.operation.cancel-copy', { unitId, sheetId })
        if (!accepted && task === requestNumber && context.active() && context.studio() === studio
          && context.workbook() === view && context.sheetId() === sheetId) context.notify({ type: 'error', message: '取消复制未能完成。' })
        return accepted
      }
      clipboardStore().cancelCopyMark()
      return true
    } catch (error) {
      if (task === requestNumber && context.active() && context.studio() === studio
        && context.workbook() === view && context.sheetId() === sheetId) {
        context.notify({ type: 'error', message: error instanceof Error ? error.message : '取消复制失败。' })
      }
      return false
    }
  }
  function commandInput(params: unknown): SheetClipboardUiInput {
    if (params === undefined) return {}
    if (typeof params === 'string') return { value: params }
    if (!params || typeof params !== 'object' || Array.isArray(params)) throw new TypeError('剪贴板参数无效。')
    const source = params as Record<string, unknown>
    const input: SheetClipboardUiInput = normalizeSheetClipboardContentAliases(source)
    for (const key of ['mode', 'value', 'type', 'clipboardId'] as const) {
      const value = source[key]
      if (value === undefined) continue
      if (typeof value !== 'string' || key === 'clipboardId' && !value) throw new TypeError('剪贴板参数无效。')
      input[key] = value
    }
    return input
  }
  async function runClipboardCommand(commandId: string, params?: unknown): Promise<SheetClipboardCopyResult | SheetClipboardPasteResult | boolean | undefined> {
    const action = resolveSheetClipboardCommand(commandId)
    if (!action) return undefined
    clearNativePasteMode()
    if (action.action === 'cancel-copy') return cancelCopyMark()
    cancelImageRead()
    const requestedPaste = action.action === 'optional-paste' ? recentPaste() : undefined
    const task = ++requestNumber, host = begin()
    if (!host) return undefined
    try {
      if (action.action === 'copy' || action.action === 'cut') {
        const pending = copyAsync(host, action.action === 'cut' ? 'sheet.command.cut' : action.formulaOnly ? 'sheet.command.copy-formulas' : 'sheet.command.copy', !!action.formulaOnly, action.action === 'cut', task)
        const pendingWrite = asynchronousCopy(host, !!action.formulaOnly) && system.writePending
          ? system.writePending(pending.then(result => {
            if (!result.accepted || !copyCurrent(host, result, task)) throw new ComputeError('COMPUTE_CANCELLED', '复制已取消')
            return result
          }), { current: () => task === requestNumber && host.current() }) : undefined
        if (pendingWrite) void pendingWrite.catch(() => {})
        const result = await pending
        if (result.accepted && copyCurrent(host, result, task)) {
          try {
            if (!(pendingWrite ? await pendingWrite : await writeClipboard({ ...result, image: result.imageClipboard?.entries.length === 1 ? result.imageClipboard.entries[0]!.image.resource : undefined },
              () => copyCurrent(host, result, task)))
              && host.sameTarget() && task === requestNumber) context.notify({ type: 'info', message: '系统剪贴板不可用，内容已保留在工作台内。' })
          } catch { if (host.sameTarget() && task === requestNumber) context.notify({ type: 'info', message: '系统剪贴板写入失败，内容已保留在工作台内。' }) }
          focusWhenCurrent(host, () => copyCurrent(host, result, task) && host.selectionUnchanged(), task)
        }
        return result
      }
      const input = commandInput(params)
      const mode = sheetClipboardPasteMode(input.mode, input.value, action.mode, input.type)
      const type = input.type as SheetClipboardCommandInput['type']
      if (action.action === 'optional-paste') {
        if (context.cellClipboardEnabled?.() === false) return drawingOnlyPaste()
        let result: SheetClipboardPasteResult
        const recent = recentPaste()
        if (!recent || recent !== requestedPaste || recent.target.unitId !== host.unitId || recent.target.sheetId !== host.sheetId
          || input.clipboardId !== undefined && input.clipboardId !== recent.clipboard.id) {
          const stale: SheetClipboardPasteResult = { accepted: false, changed: false, ranges: [], issues: [], reason: 'stale-paste' }
          if (host.sameTarget()) report(stale)
          return stale
        }
        if (context.permission) {
          // The same prediction used by the menu checks both new writes and the previous mode's restoration.
          assertUiPermission(host, 'sheet.command.paste', recent.clipboard, mode, recent.target, recent.originalSheets, recent.mode)
          if (!host.current() || task !== requestNumber || recentPaste() !== recent) return stalePaste()
        }
        if (host.studio) {
          const request: SheetClipboardCommandInput = {
            ...host.request, mode, ...(input.value ? { value: input.value } : {}), ...(type ? { type } : {}),
            clipboardId: recent.clipboard.id,
          }
          const large = sheetPasteWorkArea(recent.target.range, recent.clipboard.rows.length, recent.clipboard.columns.length) > SHEET_RANGE_WORKER_THRESHOLD
          result = large ? await rangeTask.run('切换粘贴方式', options => host.studio!.executeCommand('sheet.command.optional-paste-async', { ...request, ...options }))
            : host.studio.executeCommandSync<SheetClipboardCommandInput, SheetClipboardPasteResult>('sheet.command.optional-paste', request)
          publishStudio(host, result, task)
        } else {
          const standalone = standaloneRecent.value
          result = standalone && standalone.view === host.view && standalone.signature === JSON.stringify(host.view)
            && (input.clipboardId === undefined || input.clipboardId === standalone.clipboard.id)
            ? await pasteStandalone(host, standalone.clipboard, mode, task, standalone)
            : { accepted: false, changed: false, ranges: [], issues: [], reason: 'stale-paste' }
        }
        if (host.sameTarget()) report(result)
        return result
      }
      const clipboardId = input.clipboardId ?? clipboardStore().imageClipboard?.id ?? clipboardStore().clipboard?.id
      let content: SheetSystemClipboardContent | undefined
      let readFailure: unknown
      if (input.text !== undefined || input.html !== undefined) content = { text: input.text, html: input.html }
      else if (mode !== SheetPasteModes.Link && input.clipboardId === undefined && sheetSystemClipboardAvailable(system)) {
        pendingRead = task
        try { content = await system.read() }
        catch (error) { readFailure = error; content = undefined }
        finally { if (pendingRead === task) pendingRead = undefined }
      }
      if (!host.current() || task !== requestNumber) return stalePaste()
      if (content?.files?.length && sheetClipboardUsesFiles(content.html, content.files.length)
        && !imageSource(content, input.clipboardId) && (mode === SheetPasteModes.All || mode === SheetPasteModes.ExceptBorders)) return await pasteFiles(host, content.files, task, content)
      if (content?.html && /<img\b/i.test(content.html)) content = await prepareContent(host, content, task)
      if (!host.current() || task !== requestNumber) return stalePaste()
      const result = await paste(host, commandId, mode, task, content, clipboardId, input.value, input.clipboardId, type)
      if (readFailure !== undefined && result.reason === 'empty-clipboard') throw readFailure
      if (host.sameTarget()) report(result)
      return result
    } catch (error) {
      if (!(error instanceof ComputeError && error.code === 'COMPUTE_CANCELLED') && host.sameTarget() && task === requestNumber) {
        context.notify({ type: 'error', message: error instanceof Error ? error.message : '剪贴板操作失败。' })
        if (action.action === 'paste') focusWhenCurrent(host, () => host.current() && host.selectionUnchanged(), task)
      }
      return undefined
    }
  }
  function handleCopy(event: ClipboardEvent, cut = false): void {
    clearNativePasteMode()
    if (event.defaultPrevented || nativeTextTarget(event)) return
    event.preventDefault(); event.stopPropagation()
    cancelImageRead()
    const task = ++requestNumber, host = begin()
    if (!host) return
    if (asynchronousCopy(host)) {
      const pending = copyAsync(host, cut ? 'sheet.command.cut' : 'sheet.command.copy', false, cut, task)
      const current = () => task === requestNumber && host.current()
      const content = pending.then(result => { if (!result.accepted || !copyCurrent(host, result, task)) throw new ComputeError('COMPUTE_CANCELLED', '复制已取消'); return result })
      const write = system.writePending ? system.writePending(content, { current }) : content.then(result => writeClipboard(result, current))
      void write.then(written => { if (!written && current()) context.notify({ type: 'info', message: '系统剪贴板不可用，内容已保留在工作台内。' }) })
        .catch(error => { if (current() && !(error instanceof ComputeError && error.code === 'COMPUTE_CANCELLED')) context.notify({ type: 'error', message: error instanceof Error ? error.message : '复制失败。' }) })
      return
    }
    try {
      const result = copy(host, cut ? 'sheet.command.cut' : 'sheet.command.copy', false, cut)
      if (result.accepted && copyCurrent(host, result, task)) {
        event.clipboardData?.setData('text/plain', result.plain)
        event.clipboardData?.setData('text/html', result.html)
        if (result.imageClipboard?.entries.length === 1) void writeClipboard({ plain: result.plain, html: result.html,
          image: result.imageClipboard.entries[0]!.image.resource }, () => copyCurrent(host, result, task)).catch(() => {
          if (copyCurrent(host, result, task)) context.notify({ type: 'info', message: '原生图片剪贴板写入失败，图片已保留在工作台和 HTML 剪贴板中。' })
        })
      }
    } catch (error) { if (host.sameTarget()) context.notify({ type: 'error', message: error instanceof Error ? error.message : '复制失败。' }) }
  }
  function handlePaste(event: ClipboardEvent): void {
    const mode: SheetPasteMode = nativeValuesPending ? 'values' : 'all'
    clearNativePasteMode()
    if (event.defaultPrevented || nativeTextTarget(event)) return
    event.preventDefault(); event.stopPropagation()
    cancelImageRead()
    const task = ++requestNumber, host = begin()
    if (!host) return
    const failed = (error: unknown) => {
      if (host.sameTarget() && task === requestNumber && !(error instanceof DOMException && error.name === 'AbortError')
        && !(error instanceof ComputeError && error.code === 'COMPUTE_CANCELLED')) {
        context.notify({ type: 'error', message: error instanceof Error ? error.message : '粘贴失败。' })
      }
    }
    try {
      const content: SheetSystemClipboardContent | undefined = event.clipboardData ? { text: event.clipboardData.getData('text/plain'), html: event.clipboardData.getData('text/html'),
        files: Array.from(event.clipboardData.files).filter(file => file.type.startsWith('image/')) } : undefined
      const apply = async (prepared: SheetSystemClipboardContent | undefined): Promise<void> => {
        const result = await paste(host, 'sheet.command.paste', mode, task, prepared, clipboardStore().imageClipboard?.id ?? clipboardStore().clipboard?.id)
        if (host.sameTarget() && task === requestNumber) report(result)
      }
      if (content?.files?.length && sheetClipboardUsesFiles(content.html, content.files.length)
        && !imageSource(content) && mode === SheetPasteModes.All) void pasteFiles(host, content.files, task, content).catch(failed)
      else if (content?.html && /<img\b/i.test(content.html)) void prepareContent(host, content, task).then(apply).catch(failed)
      else void apply(content).catch(failed)
    } catch (error) { failed(error) }
  }
  function handleClipboardKeydown(event: KeyboardEvent): boolean {
    clearNativePasteMode()
    if (!context.active() || event.defaultPrevented || event.isComposing || event.keyCode === 229 || nativeTextTarget(event)) return false
    if (event.key === 'Escape' && !context.editing() && (rangeTask.state.value || clipboardStore().copyMark || pasteOptions.value || standaloneRecent.value || pendingRead !== undefined)) {
      event.preventDefault(); cancelCopyMark(); return true
    }
    if ((event.ctrlKey || event.metaKey) && ['c', 'x', 'v'].includes(event.key.toLowerCase())) {
      if (event.key.toLowerCase() === 'v' && event.shiftKey) {
        // A browser or host may consume the shortcut without dispatching paste.
        nativeValuesPending = true
        nativePasteWindow = event.view ?? (typeof window === 'undefined' ? undefined : window)
        nativePasteWindow?.addEventListener('keyup', clearNativePasteMode, true)
        nativePasteWindow?.addEventListener('blur', clearNativePasteMode)
      }
      return true // Browser dispatches the actual copy/cut/paste event; keydown must keep its default action.
    }
    return false
  }
  return { capabilities, copyRange, pasteOptions, pasteOptionsCapabilities, runClipboardCommand, handleCopy, handlePaste, handleClipboardKeydown, cancelCopyMark, rangeTask }
}
