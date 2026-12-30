import { provideSheetSelectAll } from './use-sheet-select-all.ts'
import { provideSheetTableFilterAnchor } from './use-sheet-table-filter-anchor.ts'
import { computed, nextTick, onBeforeUnmount, shallowRef, watch, type Ref } from 'vue'
import { FOffice } from '../../api/facade.ts'
import type { OfficeStudio } from '../../api/office-studio.ts'
import type { CellRange } from '../../domain/model.ts'
import { nativeSheetRestriction } from '../../domain/sheet-native-protection.ts'
import { bindWorkbookCommandGuard, workbookCommandParamsSignature } from '../../api/workbook-command-guards.ts'
import { readChartSheet } from '../../features/charts/chart-sheet-model.ts'
import { canEditProtectedRanges, canEditWorksheetProtection, canViewProtectedRanges, canViewWorksheetProtection } from '../../features/sheet-protection/range-protection.ts'
import { assertSheetRangesEditable, sheetRangeContainsCell, sheetRangesEqual } from '../../features/sheet-workbench/sheet-range-command.ts'
import { prepareSmartSheetFilterRange } from '../../features/sheet-sort-filter/sheet-data-range.ts'
import { prepareSheetQuickSortRange } from '../../features/sheet-sort-filter/sheet-quick-sort-range.ts'
import { dataPanelAddress, type PanelSortRangeSelection } from '../../features/sheet-sort-filter/sheet-data-panel-state.ts'
import { sheetFilterPermissionRanges } from '../../features/sheet-sort-filter/sheet-filter-column.ts'
import { SHEET_TABLE_FILTER_COMMANDS, sheetTableDataRange, sheetTableHeaderFilterVisible } from '../../features/sheet-tables/sheet-table-filter.ts'
import type { SheetTableConfigPublication } from '../../features/sheet-tables/sheet-table-config.ts'

export interface SheetSortFilterHostState {
  studio?: OfficeStudio
  unitId?: string
  sheetId: string
  userId: string
  active: boolean
  blocked: boolean
  ranges: readonly CellRange[]
  primary?: { row: number; column: number }
}
interface SheetSortFilterOwner {
  studio: OfficeStudio
  unitId: string
  sheetId: string
  userId: string
  lifetime: number
  revision: number
  historyGeneration: number
  signature: string
  sourceRange: CellRange
  primary: { row: number; column: number }
  tableId?: string
  tableSignature?: string
}
export interface SheetSortFilterWorkbenchOptions {
  state(): SheetSortFilterHostState
  selectAllStandalone?: (options: { expandToGapFirst?: boolean; loop?: boolean }) => boolean
  open: Ref<boolean>
  mode: Ref<'sort' | 'filter'>
  sourceRange: Ref<string>
  sourcePrimary: Ref<{ row: number; column: number } | undefined>
  tableId: Ref<string | undefined>
  busy: Ref<boolean>
  progress: Ref<string>
  refresh(studio: OfficeStudio, unitId: string, current: () => boolean): void
  focus(): void
  notify(type: 'error' | 'info', message: string): void
}
export interface SheetQuickSortRangeRequest {
  sourceRange: CellRange
  expandedRange: CellRange
  ascending: boolean
  canExtend: boolean
  extendDisabledReason?: string
}

/** Owns UI requests and cancellation only; all content uses the registered Studio commands. */
export function useSheetSortFilterWorkbench(options: SheetSortFilterWorkbenchOptions) {
  provideSheetSelectAll(options)
  const anchorHost = provideSheetTableFilterAnchor(), tableAnchor = anchorHost.target
  const pending = shallowRef<SheetSortFilterOwner>()
  const quickSortRequest = shallowRef<SheetQuickSortRangeRequest>()
  let quickSortOwner: SheetSortFilterOwner | undefined
  let resolveQuickSort: ((range: CellRange | undefined) => void) | undefined
  let lifetime = 0, sortGeneration = 0, controller: AbortController | undefined
  const signature = (studio: OfficeStudio, unitId: string, sheetId: string) => {
    const selection = studio.getSelectionState(unitId, sheetId)
    return JSON.stringify(selection ? { ranges: selection.ranges, primary: selection.primary, activeRangeIndex: selection.activeRangeIndex } : null)
  }
  function current(owner: SheetSortFilterOwner, checkRevision = false, checkSelection = true, checkTableShape = true, allowRemovedTable = false): boolean {
    const state = options.state(), model = owner.studio.getWorkbookModel(owner.unitId)
    const sheet = model?.sheets.find(sheet => sheet.id === owner.sheetId)
    const table = owner.tableId ? model?.tables?.find(table => table.id === owner.tableId && table.sheetId === owner.sheetId) : undefined
    return !owner.studio.isDisposed && owner.lifetime === lifetime && state.studio === owner.studio && state.unitId === owner.unitId
      && state.sheetId === owner.sheetId && state.userId === owner.userId && state.active && !state.blocked
      && owner.studio.activeWorkbookId === owner.unitId && owner.studio.editor.state.activeKind === 'workbook'
      && model?.activeSheetId === owner.sheetId && !!sheet
      && (!owner.tableId || !table && allowRemovedTable || !!table && (!checkTableShape || JSON.stringify({ range: table.range, columns: table.columns.map(column => column.id),
        showHeaderRow: table.showHeaderRow, showTotalsRow: table.showTotalsRow }) === owner.tableSignature))
      && canEditWorksheetProtection(sheet, state.userId) && canEditProtectedRanges(sheet, sheetFilterPermissionRanges(sheet, owner.sourceRange), state.userId)
      && canViewWorksheetProtection(sheet, state.userId) && canViewProtectedRanges(sheet, sheetFilterPermissionRanges(sheet, owner.sourceRange), state.userId)
      && owner.studio.editor.history.captureSavepoint(owner.unitId).generation === owner.historyGeneration
      && (!checkRevision || owner.studio.getWorkbookRevision(owner.unitId) === owner.revision)
      && (!checkSelection || signature(owner.studio, owner.unitId, owner.sheetId) === owner.signature)
  }
  function capture(target?: { range: CellRange; primary: { row: number; column: number }; tableId?: string }): SheetSortFilterOwner {
    const state = options.state(), range = target?.range ?? (state.ranges.length === 1 ? state.ranges[0] : undefined), primary = target?.primary ?? state.primary
    if (!state.studio || !state.unitId || !range || !primary || !sheetRangeContainsCell(range, primary.row, primary.column)) {
      throw new Error('请选择一个数据区域及其活动单元格。')
    }
    const owner: SheetSortFilterOwner = { studio: state.studio, unitId: state.unitId, sheetId: state.sheetId,
      userId: state.userId, lifetime, revision: state.studio.getWorkbookRevision(state.unitId),
      historyGeneration: state.studio.editor.history.captureSavepoint(state.unitId).generation,
      signature: signature(state.studio, state.unitId, state.sheetId), sourceRange: { ...range }, primary: { ...primary } }
    if (target?.tableId) {
      const table = state.studio.getWorkbookModel(state.unitId)?.tables?.find(table => table.id === target.tableId && table.sheetId === state.sheetId)
      if (!table) throw new Error('筛选或排序的目标表格已移除。')
      owner.tableId = table.id
      owner.tableSignature = JSON.stringify({ range: table.range, columns: table.columns.map(column => column.id),
        showHeaderRow: table.showHeaderRow, showTotalsRow: table.showTotalsRow })
    }
    if (!current(owner, true)) throw new Error('当前编辑器无法执行排序或筛选。')
    const sheet = owner.studio.getWorkbookModel(owner.unitId)!.sheets.find(sheet => sheet.id === owner.sheetId)!
    assertSheetRangesEditable(sheet, sheetFilterPermissionRanges(sheet, range), state.userId)
    return owner
  }
  const canUseDataRange = computed(() => {
    const state = options.state(), source = state.ranges.length === 1 ? state.ranges[0] : undefined
    const sheet = state.studio && state.unitId ? state.studio.getWorkbookModel(state.unitId)?.sheets.find(sheet => sheet.id === state.sheetId) : undefined
    return !!(state.studio && state.unitId && sheet && source && state.primary && state.active && !state.blocked
      && !options.open.value && !options.busy.value && sheetRangeContainsCell(source, state.primary.row, state.primary.column)
      && state.studio.activeWorkbookId === state.unitId && state.studio.editor.state.activeKind === 'workbook'
      && canEditWorksheetProtection(sheet, state.userId) && canEditProtectedRanges(sheet, sheetFilterPermissionRanges(sheet, source), state.userId)
      && canViewWorksheetProtection(sheet, state.userId) && canViewProtectedRanges(sheet, sheetFilterPermissionRanges(sheet, source), state.userId))
  })
  const activeTable = computed(() => {
    const state = options.state(), source = state.ranges.length === 1 ? state.ranges[0] : undefined
    return state.studio && state.unitId && source && state.primary ? state.studio.getWorkbookModel(state.unitId)?.tables?.find(table => table.sheetId === state.sheetId
      && sheetRangeContainsCell(table.range, state.primary!.row, state.primary!.column)
      && source.startRow >= table.range.startRow && source.endRow <= table.range.endRow
      && source.startCol >= table.range.startCol && source.endCol <= table.range.endCol) : undefined
  })
  const canSort = computed(() => canUseDataRange.value && (!activeTable.value || !!sheetTableDataRange(activeTable.value)))
  const filterToolbar = computed(() => {
    const state = options.state(), studio = state.studio, unitId = state.unitId
    const model = studio && unitId ? studio.getWorkbookModel(unitId) : undefined
    const sheet = model?.sheets.find(item => item.id === state.sheetId), table = activeTable.value
    const filter = table ? table.autoFilter : sheet?.autoFilter, range = table?.range ?? filter?.range
    const ranges = sheet && range ? sheetFilterPermissionRanges(sheet, range) : []
    const ready = !!(studio && !studio.isReadOnly && !studio.isDisposed && sheet && state.active && !state.blocked
      && !options.open.value && !options.busy.value && studio.activeWorkbookId === unitId && studio.editor.state.activeKind === 'workbook'
      && model?.activeSheetId === state.sheetId && !readChartSheet(sheet) && !nativeSheetRestriction(sheet.nativeProtection, 'autoFilter'))
    const rangeEditable = !!(ready && sheet && range && canEditWorksheetProtection(sheet, state.userId)
      && canViewWorksheetProtection(sheet, state.userId) && canEditProtectedRanges(sheet, ranges, state.userId)
      && canViewProtectedRanges(sheet, ranges, state.userId))
    const hasCriteria = Object.keys(filter?.columns ?? {}).length > 0
    return { range, enabled: table ? table.showAutoFilter !== false : !!filter, hasCriteria,
      canToggle: range ? rangeEditable : ready && canUseDataRange.value,
      canEditCriteria: rangeEditable && hasCriteria, rangeEditable }
  })
  const panelEditable = computed(() => !!pending.value && options.open.value && current(pending.value))
  const quickSortEditable = computed(() => !!quickSortRequest.value && !!quickSortOwner && current(quickSortOwner, true))

  function finishQuickSort(range?: CellRange): void {
    const resolve = resolveQuickSort
    resolveQuickSort = undefined; quickSortRequest.value = undefined; quickSortOwner = undefined
    resolve?.(range)
  }
  function cancelSort(): void { sortGeneration++; controller?.abort(); controller = undefined; finishQuickSort(); options.busy.value = false }
  function chooseQuickSortRange(choice: 'keep' | 'extend' | 'cancel'): void {
    const request = quickSortRequest.value, owner = quickSortOwner
    if (!request || !owner) return
    if (choice === 'cancel') {
      cancelSort()
      void nextTick(() => { if (current(owner)) options.focus() })
      return
    }
    if (!current(owner, true)) { cancelSort(); options.notify('error', '数据、选区或权限已改变，请重新执行排序。'); return }
    if (choice === 'extend' && !request.canExtend) return
    finishQuickSort(choice === 'extend' ? request.expandedRange : request.sourceRange)
  }
  function retire(): void { lifetime++; cancelSort(); pending.value = undefined; options.open.value = false; options.tableId.value = undefined }
  watch([() => options.state().studio, () => options.state().unitId, () => options.state().sheetId,
    () => options.state().userId, () => options.state().active], retire, { flush: 'sync' })
  watch(() => options.state().blocked, blocked => { if (blocked) cancelSort() }, { flush: 'sync' })
  watch(options.open, open => {
    if (open) return
    const owner = pending.value
    pending.value = undefined
    tableAnchor.value = undefined
    options.tableId.value = undefined
    if (owner && !anchorHost.dismissing) void nextTick(() => { if (!options.open.value && current(owner)) options.focus() })
  }, { flush: 'sync' })
  watch(() => options.state().studio, (studio, _previous, onCleanup) => {
    if (!studio) return
    const disposed = studio.events.addEvent('WorkbookDisposed', event => { if (event.workbookId === options.state().unitId) retire() })
    const lifecycle = studio.events.addEvent('LifeCycleChanged', event => { if (event.stage === 'disposed') retire() })
    onCleanup(() => { disposed.dispose(); lifecycle.dispose() })
  }, { immediate: true, flush: 'sync' })
  onBeforeUnmount(retire)

  function publishRange(owner: SheetSortFilterOwner, range: CellRange): void {
    if (!current(owner, true)) throw new Error('数据、选区或编辑状态已改变，请重新选择数据区域。')
    const sheet = owner.studio.getWorkbookModel(owner.unitId)!.sheets.find(sheet => sheet.id === owner.sheetId)!
    assertSheetRangesEditable(sheet, [owner.sourceRange, range], owner.userId)
    if (!canViewProtectedRanges(sheet, [range], owner.userId)) throw new Error('目标区域受保护，当前用户没有查看权限。')
    if (sheetRangesEqual(owner.sourceRange, range)) return
    owner.studio.setSelections(owner.unitId, owner.sheetId, [{ startRow: range.startRow, endRow: range.endRow,
      startColumn: range.startCol, endColumn: range.endCol }], { primary: owner.primary, activeRangeIndex: 0 })
    const selected = owner.studio.getSelectionState(owner.unitId, owner.sheetId)
    const actual = selected?.ranges[0]
    if (!current(owner, true, false) || selected?.ranges.length !== 1 || !actual
      || actual.startRow !== range.startRow || actual.endRow !== range.endRow || actual.startColumn !== range.startCol || actual.endColumn !== range.endCol
      || selected.primary?.row !== owner.primary.row || selected.primary?.column !== owner.primary.column) {
      throw new Error('排序选区已被新的编辑器操作替换。')
    }
    owner.signature = signature(owner.studio, owner.unitId, owner.sheetId)
  }
  function openDataPanel(mode: 'sort' | 'filter', column?: number, tableId?: string): boolean {
    const existingRange = mode === 'filter' ? filterToolbar.value.range : undefined
    if (column === undefined && !(existingRange ? filterToolbar.value.rangeEditable : canUseDataRange.value)) return false
    try {
      const state = options.state(), filter = state.studio && state.unitId
        ? state.studio.getWorkbookModel(state.unitId)?.sheets.find(sheet => sheet.id === state.sheetId)?.autoFilter : undefined
      const table = tableId && state.unitId ? state.studio?.getWorkbookModel(state.unitId)?.tables?.find(table => table.id === tableId && table.sheetId === state.sheetId)
        : column === undefined ? activeTable.value : undefined
      if (tableId && !table) return false
      if (table && (column !== undefined && !sheetTableHeaderFilterVisible(table, column) || options.busy.value)) return false
      if (table && options.open.value) {
        const opened = tableAnchor.value
        if (!opened || !pending.value || !current(pending.value, true) || !tableId || mode !== 'filter' || column === undefined) return false
        if (opened.unitId === state.unitId && opened.sheetId === state.sheetId && opened.tableId === tableId
          && opened.row === table.range.startRow && opened.column === column) {
          options.open.value = false
          return true
        }
      }
      if (!table && column !== undefined && (mode !== 'filter' || !filter || !Number.isSafeInteger(column)
        || column < filter.range.startCol || column > filter.range.endCol || options.open.value || options.busy.value)) return false
      const range = table?.range ?? (column === undefined ? existingRange : filter?.range)
      const selectedColumn = state.primary?.column
      const owner = capture(range ? { range, tableId: table?.id, primary: { row: range.startRow,
        column: column ?? (selectedColumn !== undefined && selectedColumn >= range.startCol && selectedColumn <= range.endCol ? selectedColumn : range.startCol) } } : undefined)
      tableAnchor.value = table && tableId && mode === 'filter' && column !== undefined
        ? { unitId: owner.unitId, sheetId: owner.sheetId, tableId, row: table.range.startRow, column } : undefined
      options.mode.value = mode; options.sourceRange.value = dataPanelAddress(owner.sourceRange)
      options.tableId.value = owner.tableId
      options.sourcePrimary.value = { ...owner.primary }; pending.value = owner; options.open.value = true
      return true
    } catch (failure) { options.notify('error', failure instanceof Error ? failure.message : String(failure)); return false }
  }
  function selectDataPanelSortRange(input: PanelSortRangeSelection): boolean {
    const owner = pending.value
    if (!owner || !options.open.value || input.unitId !== owner.unitId || input.sheetId !== owner.sheetId
      || input.expectedRevision !== owner.revision || !sheetRangesEqual(input.sourceRange, owner.sourceRange)
      || input.primary.row !== owner.primary.row || input.primary.column !== owner.primary.column) return false
    publishRange(owner, input.range)
    return current(owner, true)
  }
  function assertDataPanelCurrent(expectedRevision?: number): void {
    const owner = pending.value
    if (!owner || !options.open.value || !current(owner)
      || expectedRevision !== undefined && owner.studio.getWorkbookRevision(owner.unitId) !== expectedRevision) {
      throw new Error('数据、选区或编辑状态已改变，请重新读取数据区域。')
    }
    if (expectedRevision !== undefined) owner.revision = expectedRevision
  }
  function receiveDataPanelChange(change?: SheetTableConfigPublication): void {
    const owner = pending.value
    if (change) {
      if (!owner || change.unitId !== owner.unitId || change.sheetId !== owner.sheetId || change.tableId !== owner.tableId
        || change.userId !== owner.userId || change.historyGeneration !== owner.historyGeneration || change.baseRevision !== owner.revision
        || change.revision !== owner.studio.getWorkbookRevision(owner.unitId) || change.revision !== change.baseRevision + 1
        || !current(owner, false, false, false, change.removed === true)) return
      const table = owner.studio.getWorkbookModel(owner.unitId)?.tables?.find(table => table.id === owner.tableId && table.sheetId === owner.sheetId)
      const selected = owner.studio.getSelectionState(owner.unitId, owner.sheetId)
      if (selected?.primary?.row !== change.primary.row || selected.primary.column !== change.primary.column) return
      if (change.removed) {
        if (table || change.columnIds.length || !sheetRangesEqual(owner.sourceRange, change.range)) return
        owner.tableId = undefined; owner.tableSignature = undefined
      } else {
        if (!table || !sheetRangesEqual(table.range, change.range) || JSON.stringify(table.columns.map(column => column.id)) !== JSON.stringify(change.columnIds)) return
        owner.sourceRange = { ...table.range }
        owner.tableSignature = JSON.stringify({ range: table.range, columns: table.columns.map(column => column.id), showHeaderRow: table.showHeaderRow, showTotalsRow: table.showTotalsRow })
      }
      owner.revision = change.revision; owner.primary = { ...change.primary }
      owner.signature = signature(owner.studio, owner.unitId, owner.sheetId)
    }
    if (owner && current(owner)) {
      owner.revision = owner.studio.getWorkbookRevision(owner.unitId)
      options.refresh(owner.studio, owner.unitId, () => current(owner))
    }
  }
  async function sortSelection(ascending: boolean, extendSelection?: boolean): Promise<void> {
    if (!canUseDataRange.value) return
    const table = activeTable.value
    if (table) {
      const state = options.state(), owner = capture({ range: table.range, primary: state.primary!, tableId: table.id })
      const version = ++sortGeneration, task = new AbortController()
      controller = task; options.busy.value = true; options.progress.value = '正在排序表格…'
      const assertCurrent = () => { task.signal.throwIfAborted(); if (version !== sortGeneration || !current(owner, true)) throw new Error('表格排序目标已改变。') }
      try {
        await owner.studio.executeCommand(SHEET_TABLE_FILTER_COMMANDS.sort, { unitId: owner.unitId, sheetId: owner.sheetId, tableId: table.id,
          criteria: [{ column: owner.primary.column, direction: ascending ? 'ascending' : 'descending' }], signal: task.signal, assertCurrent,
          expectedRevision: owner.revision, expectedHistoryGeneration: owner.historyGeneration, expectedUserId: owner.userId, host: 'workbench',
          onProgress: (progress: import('../../compute/protocol.ts').ComputeProgress) => { if (version === sortGeneration && current(owner)) options.progress.value = `表格排序：${progress.processed.toLocaleString()} / ${progress.total.toLocaleString()}` } })
        if (version === sortGeneration && current(owner)) options.refresh(owner.studio, owner.unitId, () => current(owner))
      } catch (failure) { if (!task.signal.aborted && version === sortGeneration) throw failure }
      finally { if (version === sortGeneration) { options.busy.value = false; controller = undefined } }
      return
    }
    const owner = capture(), sheet = owner.studio.getWorkbookModel(owner.unitId)!.sheets.find(sheet => sheet.id === owner.sheetId)!
    const plan = prepareSheetQuickSortRange(sheet, owner.sourceRange, owner.primary, extendSelection)
    let range: CellRange | undefined = plan.range
    if (plan.requiresConfirmation) {
      const canExtend = canViewProtectedRanges(sheet, [plan.expandedRange], owner.userId) && canEditProtectedRanges(sheet, [plan.expandedRange], owner.userId)
      const requestVersion = ++sortGeneration
      range = await new Promise<CellRange | undefined>(resolve => {
        resolveQuickSort = resolve; quickSortOwner = owner
        quickSortRequest.value = { sourceRange: plan.sourceRange, expandedRange: plan.expandedRange, ascending, canExtend,
          ...(!canExtend ? { extendDisabledReason: '相邻区域受保护，只能对当前选区排序。' } : {}) }
        options.busy.value = true; options.progress.value = '请选择排序区域…'
      })
      if (requestVersion !== sortGeneration) return
      options.busy.value = false
      if (!range) return
      if (!current(owner, true)) throw new Error('数据、选区或编辑状态已改变，请重新执行排序。')
    }
    // A legal one-row selection has no row permutation and must not create content history.
    if (range.endRow <= range.startRow) return
    publishRange(owner, range)
    const worksheet = FOffice.newAPI(owner.studio).getWorkbook(owner.unitId)?.getSheetBySheetId(owner.sheetId)
    if (!worksheet) return
    const version = ++sortGeneration, task = new AbortController()
    controller = task; options.busy.value = true; options.progress.value = '正在排序…'
    const assertCurrent = () => {
      task.signal.throwIfAborted()
      if (version !== sortGeneration || !current(owner, true)) throw new Error('排序目标已改变，旧结果没有应用。')
    }
    try {
      await worksheet.sortRange(dataPanelAddress(range), [{ column: owner.primary.column, direction: ascending ? 'ascending' : 'descending' }], {
        signal: task.signal, assertCurrent, hasHeader: plan.hasHeader,
        onProgress: progress => { if (version === sortGeneration && current(owner)) options.progress.value = progress.phase === 'initializing'
          ? '正在准备排序…' : `排序：${progress.processed.toLocaleString()} / ${progress.total.toLocaleString()}` },
      })
      if (version === sortGeneration && current(owner)) options.refresh(owner.studio, owner.unitId, () => current(owner))
    } catch (failure) { if (!task.signal.aborted && version === sortGeneration) throw failure }
    finally { if (version === sortGeneration) { options.busy.value = false; controller = undefined } }
  }
  function runAutoFilterCommand(commandId: 'sheet.command.toggle-auto-filter' | 'sheet.command.clear-filter' | 'sheet.command.reapply-filter'): void {
    const toolbar = filterToolbar.value, toggling = commandId === 'sheet.command.toggle-auto-filter'
    if (toggling ? !toolbar.canToggle : !toolbar.canEditCriteria) return
    try {
      const table = activeTable.value, filterRange = toolbar.range
      const owner = capture(filterRange ? { range: filterRange, tableId: table?.id,
        primary: { row: filterRange.startRow, column: filterRange.startCol } } : undefined)
      const sheet = owner.studio.getWorkbookModel(owner.unitId)!.sheets.find(item => item.id === owner.sheetId)!
      const range = filterRange ?? prepareSmartSheetFilterRange(sheet, owner.sourceRange)
      const ranges = sheetFilterPermissionRanges(sheet, range)
      const id = table ? toggling ? SHEET_TABLE_FILTER_COMMANDS.toggle
        : commandId === 'sheet.command.clear-filter' ? SHEET_TABLE_FILTER_COMMANDS.clear : SHEET_TABLE_FILTER_COMMANDS.reapply : commandId
      const request = { unitId: owner.unitId, sheetId: owner.sheetId, expectedRevision: owner.revision,
        ...(table ? { tableId: table.id, expectedHistoryGeneration: owner.historyGeneration, expectedUserId: owner.userId, host: 'workbench' as const }
          : toggling ? { range: { ...range } } : {}) }
      const requestSignature = workbookCommandParamsSignature(request)
      const assertCurrent = () => {
        if (!current(owner, true) || workbookCommandParamsSignature(request) !== requestSignature
          || nativeSheetRestriction(sheet.nativeProtection, 'autoFilter')
          || [commandId, id].some(command => owner.studio.getCommandDisabledReasons(command, owner.unitId).length)
          || !canViewProtectedRanges(sheet, ranges, owner.userId)) throw new Error('筛选目标、权限或命令状态已更改。')
        assertSheetRangesEditable(sheet, ranges, owner.userId)
      }
      const changed = owner.studio.executeCommandSync(id, bindWorkbookCommandGuard(request, assertCurrent))
      if (changed && current(owner)) options.refresh(owner.studio, owner.unitId, () => current(owner))
    } catch (failure) { options.notify('error', failure instanceof Error ? failure.message : String(failure)) }
  }
  return { canUseDataRange, canSort, activeTable, filterToolbar, panelEditable, quickSortRequest, quickSortEditable, chooseQuickSortRange, openDataPanel, selectDataPanelSortRange,
    assertDataPanelCurrent, receiveDataPanelChange, sortSelection, runAutoFilterCommand, cancelSort }
}
