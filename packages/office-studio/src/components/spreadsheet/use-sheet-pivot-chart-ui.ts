import { computed, onScopeDispose, ref, shallowRef, triggerRef, watch } from 'vue'
import type { OfficeStudio } from '../../api/office-studio.ts'
import { bindWorkbookCommandGuard, workbookCommandGuard } from '../../api/workbook-command-guards.ts'
import { bindSheetPivotChartUiHost, sheetPivotChartUiInput, SHEET_PIVOT_CHART_UI_COMMANDS,
  type SheetPivotChartUiCommandId, type SheetPivotChartUiInput, type SheetPivotChartUiRequest, type SheetPivotChartUiResult } from '../../api/sheet-pivot-chart-ui-commands.ts'
import type { GridRange, GridViewport } from '../../rendering/spreadsheet/layout.ts'
import type { SheetFormulaReferenceCanvasState } from '../../features/sheet-workbench/sheet-formula-reference-pick.ts'
import type { PivotChartTableReference } from '../../features/pivot/services/pivot-chart-api-types.ts'
import { readPivotChartMenuSource } from '../../features/pivot/services/pivot-chart-menu-source.ts'
import { insertSheetPivotChartFromMenu, insertSheetPivotTableFromRangeSelector,
  type SheetPivotChartInsertHost, type SheetPivotTableInsertDraft } from '../../features/pivot/services/sheet-pivot-chart-ui.ts'
import { canViewProtectedRanges, canViewWorksheetProtection, canEditWorksheetProtection } from '../../features/sheet-protection/range-protection.ts'
import { canPickSheetPivotTableRange, sheetPivotTablePickedReference, sheetPivotTableRangeGuide, sheetPivotTableReferenceSheet,
  type SheetPivotTableRangeField } from '../../features/pivot/services/sheet-pivot-table-range-pick.ts'

export interface SheetPivotTableInsertRequest {
  id: number
  request: SheetPivotChartUiRequest
  draft: SheetPivotTableInsertDraft
  current(): boolean
}
interface RangeSelectorSession extends SheetPivotTableInsertRequest {
  submit(draft: SheetPivotTableInsertDraft): Promise<PivotChartTableReference | false>
  resolve(result: PivotChartTableReference | false): void
  published?: PivotChartTableReference
}
export interface SheetPivotTableRangePreview {
  sheetId(): string
  display(sheetId: string): boolean
  close(): void
}
export interface SheetPivotTablePickedRange {
  requestId: number
  field: SheetPivotTableRangeField
  reference: string
  sequence: number
}
interface RangePickSession {
  id: number
  session: RangeSelectorSession
  field: SheetPivotTableRangeField
  sheetId: string
  preview: SheetPivotTableRangePreview
}
export interface SheetPivotChartUiOptions {
  studio(): OfficeStudio | undefined
  unitId(): string | undefined
  sheetId(): string
  active(): boolean
  root(): HTMLElement | null
  hostId: string
  blocked(commandId: SheetPivotChartUiCommandId): boolean
  refresh(studio: OfficeStudio, unitId: string): void
  activateSheet(sheetId: string): boolean
  viewport(sheetId: string): GridViewport | undefined
  openSettings(request: SheetPivotChartUiRequest): boolean
  newSheetName(): string
  focus(): void
  rangePreview?(request: SheetPivotChartUiRequest): SheetPivotTableRangePreview | undefined
}

/** UI lifetime is independent of model replacement by a successful transaction. */
export function useSheetPivotChartUi(options: SheetPivotChartUiOptions) {
  const dialog = shallowRef<RangeSelectorSession>(), open = ref(false), publishing = ref(false), error = ref('')
  const running = shallowRef<SheetPivotChartUiRequest>()
  const picking = shallowRef<RangePickSession>(), picked = shallowRef<SheetPivotTablePickedRange>()
  let sequence = 0, disposed = false
  let releasingRange = false
  let retainedDraft: { studio: OfficeStudio; key: string; draft: SheetPivotTableInsertDraft } | undefined
  let publishedPanel: { parent: SheetPivotChartUiRequest; source: SheetPivotChartUiRequest['source']; revision: number;
    sheetId: string; pivotChartId: string; navigationGeneration: number; consumed: boolean } | undefined

  function ownerCurrent(studio: OfficeStudio, unitId: string): boolean {
    return !disposed && !studio.isDisposed && options.studio() === studio && options.unitId() === unitId && options.active()
      && studio.activeWorkbookId === unitId && studio.editor.state.activeKind === 'workbook' && !!options.root()?.isConnected
  }
  function source() {
    const studio = options.studio(), unitId = options.unitId(), sheetId = options.sheetId()
    if (!studio || !unitId || !ownerCurrent(studio, unitId)) return
    const workbook = studio.getWorkbookModel(unitId), selection = studio.getSelectionState(unitId, sheetId)
    if (!workbook || workbook.activeSheetId !== sheetId || !selection) return
    return { studio, unitId, workbook, menu: readPivotChartMenuSource(workbook, sheetId, {
      primary: selection.primary, ranges: selection.ranges.map(range => ({ startRow: range.startRow, endRow: range.endRow,
        startCol: range.startColumn, endCol: range.endColumn })) }) }
  }
  const hasPivotTableSource = computed(() => !!source()?.menu?.pivotTable)
  const canOpenPivotTableSelector = computed(() => {
    if (running.value || open.value || options.blocked(SHEET_PIVOT_CHART_UI_COMMANDS.selectPivotTableRange)) return false
    const context = source(), sheet = context?.workbook.sheets.find(item => item.id === options.sheetId())
    return !!context && !!sheet && !sheet.chartSheet && !context.studio.isReadOnly && canViewWorksheetProtection(sheet, context.studio.currentUserId)
      && canEditWorksheetProtection(sheet, context.studio.currentUserId)
      && !context.studio.getCommandDisabledReasons(SHEET_PIVOT_CHART_UI_COMMANDS.selectPivotTableRange, context.unitId).length
  })
  const canInsertPivotTable = computed(() => {
    if (!canOpenPivotTableSelector.value) return false
    const context = source(), sheet = context?.workbook.sheets.find(item => item.id === options.sheetId())
    return !!context?.menu && !!sheet && canViewProtectedRanges(sheet, [context.menu.range], context.studio.currentUserId)
  })
  const canInsert = computed(() => {
    if (running.value || open.value || options.blocked(SHEET_PIVOT_CHART_UI_COMMANDS.insert)) return false
    const context = source(), sheet = context?.workbook.sheets.find(item => item.id === options.sheetId())
    if (!context?.menu || !sheet || context.studio.isReadOnly || !canViewWorksheetProtection(sheet, context.studio.currentUserId)
      || !canViewProtectedRanges(sheet, [context.menu.range], context.studio.currentUserId)
      || !canEditWorksheetProtection(sheet, context.studio.currentUserId)) return false
    return ![SHEET_PIVOT_CHART_UI_COMMANDS.insert, SHEET_PIVOT_CHART_UI_COMMANDS.openPanel, 'sheet.command.add-pivot-chart']
      .some(id => context.studio.getCommandDisabledReasons(id, context.unitId).length)
  })
  const withPivotTableAvailable = computed(() => canInsert.value && canInsertPivotTable.value)

  const draftKey = (request: SheetPivotChartUiRequest) => JSON.stringify([request.unitId, request.sheetId, request.revision,
    request.historyGeneration, request.userId, request.sourceRangeInfo])
  function releaseRangePick() {
    const pick = picking.value
    if (!pick) return
    releasingRange = true
    try { picking.value = undefined; pick.preview.close() }
    finally { releasingRange = false }
  }
  function finish(session: RangeSelectorSession, result: PivotChartTableReference | false, draft?: SheetPivotTableInsertDraft) {
    if (dialog.value !== session || !open.value) return
    releaseRangePick()
    const studio = options.studio()
    if (draft && studio && !result && session.current()) retainedDraft = { studio, key: draftKey(session.request), draft: { ...draft } }
    else retainedDraft = undefined
    session.published = result || undefined
    open.value = false; error.value = ''; session.resolve(result)
  }
  const host: SheetPivotChartInsertHost = {
    choosePivotTableDestination(request, draft, submit) {
      if (open.value) return Promise.resolve(false)
      request.assertCurrent()
      const studio = options.studio()
      if (!studio || !ownerCurrent(studio, request.unitId) || options.blocked(request.commandId)) return Promise.resolve(false)
      const restored = retainedDraft?.studio === studio && retainedDraft.key === draftKey(request) ? retainedDraft.draft : draft
      return new Promise(resolve => {
        const session: RangeSelectorSession = { id: ++sequence, request, draft: { ...restored }, submit, resolve,
          current() {
            const pick = picking.value, displayed = options.sheetId()
            const ownPreview = pick?.session === session && displayed === pick.sheetId && pick.preview.sheetId() === displayed
            if (!ownerCurrent(studio, request.unitId) || !releasingRange && displayed !== request.sheetId && !ownPreview
              || options.blocked(request.commandId)) return false
            try { request.assertCurrent(); return true } catch { return false }
          },
        }
        dialog.value = session; open.value = true; publishing.value = false; error.value = ''
      })
    },
    refresh() { const studio = options.studio(), unitId = options.unitId(); if (studio && unitId) options.refresh(studio, unitId) },
    activateSheet: options.activateSheet, viewport: options.viewport, newSheetName: options.newSheetName,
    async openPanel(request, input, assertCurrent) {
      const studio = options.studio(), sheetId = input.subUnitId, pivotChartId = input.pivotChartId
      if (!studio || running.value !== request || publishedPanel || !sheetId || !pivotChartId) return false
      assertCurrent()
      const source = studio.getWorkbookModel(request.unitId)
      if (!source) return false
      const permit = { parent: request, source, revision: studio.getWorkbookRevision(request.unitId), sheetId, pivotChartId,
        navigationGeneration: studio.workbenchNavigationGeneration, consumed: false }
      publishedPanel = permit
      try {
        const params = bindWorkbookCommandGuard(input, assertCurrent)
        return await studio.executeCommand<SheetPivotChartUiInput, boolean>(SHEET_PIVOT_CHART_UI_COMMANDS.openPanel, params)
      } finally { if (publishedPanel === permit) publishedPanel = undefined }
    },
  }
  function sameInvocation(left: SheetPivotChartUiRequest, right: SheetPivotChartUiRequest): boolean {
    return left.unitId === right.unitId && left.sheetId === right.sheetId && left.source === right.source && left.revision === right.revision
      && left.historyGeneration === right.historyGeneration && left.navigationGeneration === right.navigationGeneration && left.userId === right.userId
      && left.hostId === right.hostId
  }
  async function run(request: SheetPivotChartUiRequest): Promise<SheetPivotChartUiResult> {
    request.assertCurrent()
    const studio = options.studio()
    if (!studio || !ownerCurrent(studio, request.unitId) || options.sheetId() !== request.sheetId || options.blocked(request.commandId)) return false
    if (request.commandId === SHEET_PIVOT_CHART_UI_COMMANDS.openPanel) {
      if (open.value) return false
      const parent = running.value, permit = publishedPanel
      if (parent) {
        if (!permit || permit.consumed || permit.parent !== parent || permit.source !== request.source || permit.revision !== request.revision
          || permit.sheetId !== request.sheetId || permit.pivotChartId !== request.pivotChartId || request.fieldId !== undefined
          || permit.navigationGeneration !== request.navigationGeneration || parent.unitId !== request.unitId
          || parent.historyGeneration !== request.historyGeneration || parent.userId !== request.userId || parent.hostId !== request.hostId) return false
        permit.consumed = true
      }
      return options.openSettings(request)
    }
    const parent = running.value
    if (parent) {
      if (request.commandId !== SHEET_PIVOT_CHART_UI_COMMANDS.selectPivotTableRange || parent.commandId !== SHEET_PIVOT_CHART_UI_COMMANDS.insert
        || parent.mode !== 'withPivotTable' || parent.pivotTableRef || !sameInvocation(parent, request) || open.value) return false
      return insertSheetPivotTableFromRangeSelector(studio, request, host)
    }
    if (open.value) return false
    running.value = request
    try {
      return request.commandId === SHEET_PIVOT_CHART_UI_COMMANDS.insert ? await insertSheetPivotChartFromMenu(studio, request, host)
        : await insertSheetPivotTableFromRangeSelector(studio, request, host)
    } finally { if (running.value === request) running.value = undefined }
  }

  // Own the history unit, not a model object that content commands replace.
  watch(() => [options.studio(), options.unitId(), options.active()] as const, ([studio, unitId, active], _previous, onCleanup) => {
    if (!studio || studio.isDisposed || !unitId || !active || !studio.getWorkbookModel(unitId)) return
    const history = studio.editor.history.units[unitId]
    const binding = bindSheetPivotChartUiHost(studio, unitId, { id: options.hostId,
      active: () => ownerCurrent(studio, unitId) && studio.editor.history.units[unitId] === history,
      focused: () => {
        const root = options.root(), element = root?.ownerDocument.activeElement
        if (!root || !element) return false
        const owner = element.closest('[data-ribbon-editor-owner]')?.getAttribute('data-ribbon-editor-owner')
        return owner ? owner === options.hostId : root.contains(element)
      }, run,
    })
    onCleanup(() => {
      binding.dispose()
      const session = dialog.value
      if (session && open.value) finish(session, false)
      retainedDraft = undefined
    })
  }, { immediate: true, flush: 'sync' })
  watch(() => {
    const session = dialog.value
    if (!session || !open.value || publishing.value) return true
    return session.current()
  }, current => { const session = dialog.value; if (!current && session && open.value && !publishing.value) finish(session, false) }, { flush: 'sync' })

  function updateDraft(id: number, draft: SheetPivotTableInsertDraft) {
    const session = dialog.value
    if (!session || session.id !== id || !open.value || publishing.value || !session.current()) return
    session.draft = { ...draft }; triggerRef(dialog)
  }
  function displayPickSheet(sheetId: string): boolean {
    const pick = picking.value
    if (!pick || !open.value || publishing.value || !pick.session.current()) return false
    const sheet = pick.session.request.source.sheets.find(item => item.id === sheetId && item.visible !== false && !item.chartSheet)
    if (!sheet || !canViewWorksheetProtection(sheet, pick.session.request.userId)) return false
    const previous = pick.sheetId
    // Set the expected view before its synchronous watchers run. The canonical
    // request continues to check the unchanged Studio selection and navigation.
    pick.sheetId = sheetId
    if (pick.preview.display(sheetId)) { triggerRef(picking); return true }
    pick.sheetId = previous
    if (!pick.session.current()) finish(pick.session, false)
    return false
  }
  function beginPick(id: number, field: SheetPivotTableRangeField, draft: SheetPivotTableInsertDraft): boolean {
    const session = dialog.value
    if (!session || session.id !== id || !open.value || publishing.value || !session.current()
      || field === 'positionReference' && draft.positionType !== 'existing') return false
    updateDraft(id, draft)
    if (picking.value?.session === session && picking.value.field === field) return true
    releaseRangePick()
    if (!session.current()) return false
    const preview = options.rangePreview?.(session.request)
    if (!preview) return false
    picking.value = { id: ++sequence, session, field, sheetId: session.request.sheetId, preview }
    const sheetId = sheetPivotTableReferenceSheet(session.request.source, session.request.sheetId, draft[field])
    if (displayPickSheet(sheetId)) return true
    releaseRangePick(); return false
  }
  function stopPick(id: number) { if (picking.value?.session.id === id) releaseRangePick() }
  const rangeCanvas = computed<SheetFormulaReferenceCanvasState | undefined>(() => {
    const pick = picking.value
    if (!pick || !open.value || publishing.value || !pick.session.current()) return
    const request = pick.session.request, guide = sheetPivotTableRangeGuide(request.source, pick.sheetId,
      pick.session.draft[pick.field], pick.field, request.userId)
    const owner = 'pivot-table-range-' + options.hostId + '-' + pick.id + '-' + pick.sheetId
    return { owner, replacing: 0,
      guides: guide ? [{ source: 0, range: { startRow: guide.startRow, endRow: guide.endRow,
        startColumn: guide.startCol, endColumn: guide.endCol } }] : [],
      canSelect: range => picking.value === pick && pick.session.current() && canPickSheetPivotTableRange(request.source,
        pick.sheetId, { startRow: range.startRow, endRow: range.endRow, startCol: range.startColumn, endCol: range.endColumn }, pick.field, request.userId),
      onPreview: range => { pickRange(owner, range) } }
  })
  function pickRange(owner: string, range: GridRange): boolean {
    const pick = picking.value
    if (!pick || rangeCanvas.value?.owner !== owner || !pick.session.current() || publishing.value) return false
    const request = pick.session.request, input = { startRow: range.startRow, endRow: range.endRow,
      startCol: range.startColumn, endCol: range.endColumn }
    if (!canPickSheetPivotTableRange(request.source, pick.sheetId, input, pick.field, request.userId)) return false
    const reference = sheetPivotTablePickedReference(request.source, pick.sheetId, input, pick.field, request.userId)
    updateDraft(pick.session.id, { ...pick.session.draft, [pick.field]: reference })
    picked.value = { requestId: pick.session.id, field: pick.field, reference, sequence: ++sequence }
    return true
  }

  async function confirm(id: number, draft: SheetPivotTableInsertDraft) {
    const session = dialog.value
    if (!session || session.id !== id || !open.value || publishing.value) return false
    if (!session.current()) { finish(session, false); return false }
    releaseRangePick()
    if (!session.current()) { finish(session, false); return false }
    session.draft = { ...draft }; publishing.value = true; error.value = ''
    try {
      const result = await session.submit({ ...draft })
      if (dialog.value !== session || !open.value) return false
      if (result) { finish(session, result); return true }
      if (!session.current()) finish(session, false)
      else error.value = '数据透视表创建被取消，请检查权限或重新选择位置。'
      return false
    } catch (reason) {
      if (dialog.value === session && open.value) {
        if (!session.current()) finish(session, false)
        else error.value = reason instanceof Error ? reason.message : '未能创建数据透视表。'
      }
      return false
    } finally { if (dialog.value === session) publishing.value = false }
  }
  function cancel(id: number, draft?: SheetPivotTableInsertDraft) {
    const session = dialog.value
    if (session?.id === id && !publishing.value) finish(session, false, draft)
  }
  function closed(id: number) {
    const session = dialog.value
    if (session?.id !== id || open.value) return
    dialog.value = undefined
    if (!running.value && (session.current() || publishedTableCurrent(session))) options.focus()
  }
  function publishedTableCurrent(session: RangeSelectorSession): boolean {
    const result = session.published, studio = options.studio()
    if (!result || !studio || session.request.commandId !== SHEET_PIVOT_CHART_UI_COMMANDS.selectPivotTableRange
      || !ownerCurrent(studio, result.unitId) || options.sheetId() !== result.subUnitId
      || studio.getWorkbookRevision(result.unitId) !== session.request.revision + 1) return false
    try {
      session.request.assertHostCurrent(result.subUnitId)
      return !!studio.getWorkbookModel(result.unitId)?.pivotTables?.some(report => report.id === result.pivotTableId
        && report.anchor.subUnitId === result.subUnitId)
    } catch { return false }
  }
  async function execute(commandId: SheetPivotChartUiCommandId, raw: unknown): Promise<SheetPivotChartUiResult> {
    const studio = options.studio(), unitId = options.unitId(), input = sheetPivotChartUiInput(raw)
    if (!studio || !unitId || !ownerCurrent(studio, unitId) || input.unitId !== undefined && input.unitId !== unitId
      || input.hostId !== undefined && input.hostId !== options.hostId) return false
    const params: SheetPivotChartUiInput = { ...input, unitId, hostId: options.hostId }
    const guard = workbookCommandGuard(raw)
    if (guard) bindWorkbookCommandGuard(params, guard)
    return studio.executeCommand<SheetPivotChartUiInput, SheetPivotChartUiResult>(commandId, params)
  }
  onScopeDispose(() => {
    releaseRangePick()
    disposed = true; retainedDraft = undefined; publishedPanel = undefined
    const session = dialog.value
    if (session && open.value) finish(session, false)
    dialog.value = undefined; running.value = undefined
  })
  return { dialog, open, publishing, error, running, hasPivotTableSource, canInsert, canInsertPivotTable, canOpenPivotTableSelector, withPivotTableAvailable,
    picking, picked, rangeCanvas, beginPick, stopPick, updateDraft, displayPickSheet, pickRange, confirm, cancel, closed, execute }
}
