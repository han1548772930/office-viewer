import { nextTick, onScopeDispose, ref, shallowRef, watch } from 'vue'
import type { OfficeStudio } from '../../api/office-studio.ts'
import { bindWorkbookCommandGuard, workbookCommandGuard } from '../../api/workbook-command-guards.ts'
import { bindSheetPivotTableUiHost, sheetPivotTableUiInput, SHEET_PIVOT_TABLE_UI_COMMANDS,
  type SheetPivotTableFilterUiRequest, type SheetPivotTableUiCommandId,
  type SheetPivotTableUiInput, type SheetPivotTableUiRequest } from '../../api/sheet-pivot-table-ui-commands.ts'
import { readSheetPivotTablePanelSelection } from '../../features/pivot/services/sheet-pivot-table-ui.ts'
import { assertPivotReportReadPermission } from '../../features/pivot/services/pivot-report-permissions.ts'

export interface SheetPivotTableUiOptions {
  studio(): OfficeStudio | undefined
  unitId(): string | undefined
  sheetId(): string
  active(): boolean
  root(): HTMLElement | null
  hostId: string
  selectionIdle(): boolean
  rangeSelecting(): boolean
  blocked(): boolean
  shown(): void
  focus(): void
  notify(message: string): void
  openFilter?(request: SheetPivotTableFilterUiRequest): boolean
}
export interface SheetPivotTableSidebarContext {
  key: string
  studio: OfficeStudio
  unitId: string
  sheetId: string
  pivotTableId: string
  current(): boolean
  setOpen(value: boolean): void
  setBusy(value: boolean): void
}

/** Report selection owns one sidebar. Its lifetime survives its own content commands. */
export function useSheetPivotTableUi(options: SheetPivotTableUiOptions) {
  const context = shallowRef<SheetPivotTableSidebarContext>(), open = ref(false), busy = ref(false)
  let disposed = false, sequence = 0, lastSelection = '', pendingSelection = ''
  function ownerCurrent(studio: OfficeStudio, unitId: string): boolean {
    return !disposed && !studio.isDisposed && options.studio() === studio && options.unitId() === unitId
      && options.active() && studio.activeWorkbookId === unitId && studio.editor.state.activeKind === 'workbook'
      && !!options.root()?.isConnected
  }
  function close(restoreFocus = false, force = false): void {
    const captured = context.value
    if (!captured || !force && busy.value) return
    const current = restoreFocus && captured.current(), studio = captured.studio
    context.value = undefined; open.value = false; busy.value = false
    if (!current) return
    const user = studio.currentUserId, navigation = studio.workbenchNavigationGeneration,
      history = studio.editor.history.units[captured.unitId], generation = studio.editor.history.captureSavepoint(captured.unitId).generation,
      selection = JSON.stringify(studio.getSelectionState(captured.unitId, captured.sheetId))
    void nextTick(() => {
      if (!context.value && ownerCurrent(studio, captured.unitId) && options.sheetId() === captured.sheetId
        && studio.currentUserId === user && studio.workbenchNavigationGeneration === navigation
        && studio.editor.history.units[captured.unitId] === history
        && studio.editor.history.captureSavepoint(captured.unitId).generation === generation
        && JSON.stringify(studio.getSelectionState(captured.unitId, captured.sheetId)) === selection
        && !options.rangeSelecting() && !options.blocked()) options.focus()
    })
  }
  function show(request: SheetPivotTableUiRequest): boolean {
    const studio = options.studio()
    if (!studio || !ownerCurrent(studio, request.unitId) || options.sheetId() !== request.sheetId
      || options.rangeSelecting() || options.blocked() || busy.value) return false
    request.assertCurrent()
    const existing = context.value
    if (existing && open.value && existing.current() && existing.studio === studio && existing.unitId === request.unitId
      && existing.sheetId === request.sheetId && existing.pivotTableId === request.pivotTableId) { options.shown(); return true }
    close(false, true)
    const history = studio.editor.history.units[request.unitId], id = ++sequence
    const value: SheetPivotTableSidebarContext = { key: options.hostId + '-pivot-table-' + id,
      studio, unitId: request.unitId, sheetId: request.sheetId, pivotTableId: request.pivotTableId,
      current() {
        if (!ownerCurrent(studio, request.unitId) || !options.rangeSelecting() && options.sheetId() !== request.sheetId
          || studio.currentUserId !== request.userId || studio.workbenchNavigationGeneration !== request.navigationGeneration
          || studio.editor.history.units[request.unitId] !== history
          || studio.editor.history.captureSavepoint(request.unitId).generation !== request.historyGeneration) return false
        const model = studio.getWorkbookModel(request.unitId), report = model?.pivotTables?.find(item => item.id === request.pivotTableId
          && item.anchor.subUnitId === request.sheetId)
        if (!model || model.activeSheetId !== request.sheetId || !report) return false
        try { assertPivotReportReadPermission(model, report, request.userId); return true }
        catch { return false }
      },
      setOpen(next) { if (context.value === value && !next) close(true) },
      setBusy(next) { if (context.value === value) busy.value = next },
    }
    context.value = value; open.value = true
    lastSelection = JSON.stringify([request.unitId, request.sheetId, studio.currentUserId, studio.workbenchNavigationGeneration,
      studio.editor.history.captureSavepoint(request.unitId).generation, studio.getSelectionState(request.unitId, request.sheetId)])
    options.shown(); return true
  }
  function showFilter(request: SheetPivotTableFilterUiRequest): boolean {
    const studio = options.studio()
    if (!studio || !options.openFilter || !ownerCurrent(studio, request.unitId) || options.sheetId() !== request.sheetId
      || options.rangeSelecting() || options.blocked() || busy.value) return false
    request.assertCurrent()
    return options.openFilter(request)
  }
  async function execute(raw: unknown, commandId: SheetPivotTableUiCommandId = SHEET_PIVOT_TABLE_UI_COMMANDS.openPanel): Promise<boolean> {
    const studio = options.studio(), unitId = options.unitId(), input = sheetPivotTableUiInput(raw)
    if (!studio || !unitId || !ownerCurrent(studio, unitId) || input.unitId !== undefined && input.unitId !== unitId
      || input.hostId !== undefined && input.hostId !== options.hostId) return false
    const params: SheetPivotTableUiInput = { ...input, unitId, hostId: options.hostId }, guard = workbookCommandGuard(raw)
    if (guard) bindWorkbookCommandGuard(params, guard)
    return studio.executeCommand<SheetPivotTableUiInput, boolean>(commandId, params)
  }
  async function syncSelection(force = false): Promise<boolean> {
    const studio = options.studio(), unitId = options.unitId(), sheetId = options.sheetId()
    if (!studio || !unitId || !ownerCurrent(studio, unitId)) { close(false, true); return false }
    if (options.rangeSelecting() || !options.selectionIdle()) return false
    const model = studio.getWorkbookModel(unitId), selection = studio.getSelectionState(unitId, sheetId)
    if (!model || model.activeSheetId !== sheetId || !selection) { close(false, true); return false }
    const selectionSignature = JSON.stringify(selection), stamp = JSON.stringify([unitId, sheetId, studio.currentUserId,
      studio.workbenchNavigationGeneration, studio.editor.history.captureSavepoint(unitId).generation, selection])
    if (!force && stamp === lastSelection) return !!open.value
    const report = readSheetPivotTablePanelSelection(model, sheetId, selection.primary, studio.currentUserId),
      signature = JSON.stringify([stamp, report?.id])
    if (!report) { lastSelection = stamp; pendingSelection = ''; close(false, true); return false }
    if (signature === pendingSelection || options.blocked()) return !!open.value
    if (studio.getCommandDisabledReasons(SHEET_PIVOT_TABLE_UI_COMMANDS.openPanel, unitId).length) {
      close(false, true); return false
    }
    if (context.value?.current() && context.value.pivotTableId === report.id) { lastSelection = stamp; return true }
    if (context.value) close(false, true)
    pendingSelection = signature
    const current = (): void => {
      if (!ownerCurrent(studio, unitId) || options.sheetId() !== sheetId || options.rangeSelecting() || !options.selectionIdle()
        || pendingSelection !== signature || studio.getWorkbookModel(unitId) !== model
        || JSON.stringify(studio.getSelectionState(unitId, sheetId)) !== selectionSignature) {
        throw new RangeError('透视表侧栏的主选区已更改。')
      }
    }
    const params = bindWorkbookCommandGuard({ unitId, subUnitId: sheetId, hostId: options.hostId, pivotTableId: report.id }, current)
    try {
      const accepted = await execute(params)
      if (pendingSelection === signature && accepted) lastSelection = stamp
      return accepted
    } catch (reason) {
      if (pendingSelection === signature && ownerCurrent(studio, unitId)) options.notify(reason instanceof Error ? reason.message : String(reason))
      return false
    } finally { if (pendingSelection === signature) pendingSelection = '' }
  }
  watch([options.studio, options.unitId, options.active, () => {
    const studio = options.studio(), unitId = options.unitId()
    return studio && !studio.isDisposed && unitId ? studio.editor.history.units[unitId] : undefined
  }], ([studio, unitId, active], _previous, onCleanup) => {
    close(false, true); lastSelection = ''; pendingSelection = ''
    if (!studio || studio.isDisposed || !unitId || !active || !studio.getWorkbookModel(unitId)) return
    const history = studio.editor.history.units[unitId]
    const binding = bindSheetPivotTableUiHost(studio, unitId, { id: options.hostId,
      active: () => ownerCurrent(studio, unitId) && studio.editor.history.units[unitId] === history,
      focused: () => {
        const root = options.root(), element = root?.ownerDocument.activeElement
        if (!root || !element) return false
        const owner = element.closest('[data-ribbon-editor-owner]')?.getAttribute('data-ribbon-editor-owner')
        return owner ? owner === options.hostId : root.contains(element)
      }, open: show, openFilter: options.openFilter ? showFilter : undefined,
    })
    const changed = (id: string): void => {
      if (id !== unitId || disposed) return
      if (context.value?.current()) return
      if (context.value) close(false, true)
      void syncSelection()
    }
    const listeners = [
      studio.events.addEvent('SelectionChanged', event => { if (event.workbookId === unitId && event.sheetId === options.sheetId()) void syncSelection(true) }),
      studio.events.addEvent('PivotTableChanged', event => changed(event.unitId)),
      studio.events.addEvent('SheetStructureChanged', event => changed(event.workbookId)),
      studio.events.addEvent('Undo', event => { if (event.kind === 'workbook') changed(event.unitId) }),
      studio.events.addEvent('Redo', event => { if (event.kind === 'workbook') changed(event.unitId) }),
      studio.events.addEvent('WorkbookDisposed', event => { if (event.workbookId === unitId) close(false, true) }),
    ]
    onCleanup(() => { binding.dispose(); listeners.forEach(listener => listener.dispose()); close(false, true); pendingSelection = ''; lastSelection = '' })
  }, { immediate: true, flush: 'sync' })
  watch(() => {
    const studio = options.studio(), unitId = options.unitId()
    if (!studio || !unitId || !ownerCurrent(studio, unitId)) return [studio, unitId, options.active(), options.root()]
    return [studio, unitId, options.sheetId(), studio.currentUserId, studio.workbenchNavigationGeneration,
      studio.editor.history.captureSavepoint(unitId).generation, options.selectionIdle(), options.rangeSelecting(), options.blocked()]
  }, () => {
    if (context.value && !context.value.current()) close(false, true)
    void syncSelection()
  }, { immediate: true, flush: 'post' })
  onScopeDispose(() => { close(false, true); disposed = true; pendingSelection = ''; lastSelection = '' })
  return { context, open, busy, execute, syncSelection, close }
}
