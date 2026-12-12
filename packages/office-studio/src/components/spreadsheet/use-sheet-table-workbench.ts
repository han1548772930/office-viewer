import { bindWorkbookCommandGuard } from '../../api/workbook-command-guards.ts'
import { sheetTableResizeDraft } from '../../features/sheet-tables/sheet-table-settings-draft.ts'
import { SHEET_TABLE_CONFIG_COMMAND } from '../../features/sheet-tables/sheet-table-config.ts'
import { sheetRangesEqual } from '../../features/sheet-workbench/sheet-range-command.ts'
import { computed, getCurrentInstance, provide, type InjectionKey, nextTick, onScopeDispose, ref, shallowRef, watch } from 'vue'
import type { OfficeStudio } from '../../api/office-studio.ts'
import type { Disposable } from '../../api/events.ts'
import type { CellRange } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { SHEET_TABLE_COMMANDS, sheetTableCreationRange, type SheetTableSelectorRequest } from '../../features/sheet-tables/sheet-table-create.ts'
import { formatValidationRange } from '../../features/sheet-validation/validation-panel-state.ts'
import type { SheetFormulaReferenceCanvasState } from '../../features/sheet-workbench/sheet-formula-reference-pick.ts'
import type { GridRange } from '../../rendering/spreadsheet/layout.ts'

interface SheetTableWorkbenchState {
  studio?: OfficeStudio; unitId?: string; sheetId: string; active: boolean; blocked: boolean; userId: string
  ranges: readonly CellRange[]
}
export const sheetTableControlHost: InjectionKey<SheetTableWorkbenchOptions & { openResize(tableId: string): boolean; resizing(): boolean }> = Symbol('sheet-table-controls')
interface SheetTableWorkbenchOptions {
  state(): SheetTableWorkbenchState
  refresh(studio: OfficeStudio, unitId: string): void
  focus(): void
  canRestoreFocus(): boolean
}
interface SheetTableDialogOwner { resize?: { tableId: string; selection: string }; studio: OfficeStudio; request: SheetTableSelectorRequest; generation: number; model: object }

export function useSheetTableWorkbench(options: SheetTableWorkbenchOptions) {
  if (getCurrentInstance()) provide(sheetTableControlHost, { ...options, openResize, resizing: () => !!pending.value?.resize })
  const open = ref(false), error = ref(''), draft = ref(''), picking = ref(false), pending = shallowRef<SheetTableDialogOwner>()
  const auxiliary = ref<string>(), auxiliaryError = ref('')
  const pickerGeneration = ref(0)
  const request = computed(() => pending.value?.request)
  let sequence = 0, stopped = false, subscription: Disposable | undefined, closeOwner: SheetTableDialogOwner | undefined
  let closeFocus: Element | null | undefined
  function current(owner: SheetTableDialogOwner, revision = owner.request.expectedRevision): boolean {
    const state = options.state(), { studio, request } = owner
    return !stopped && state.active && state.studio === studio && state.unitId === request.unitId && state.sheetId === request.sheetId
      && owner.generation === sequence && !studio.isDisposed && studio.activeWorkbookId === request.unitId
      && studio.editor.state.activeKind === 'workbook' && studio.getWorkbookModel(request.unitId) === owner.model
      && studio.getWorkbookModel(request.unitId)?.activeSheetId === request.sheetId
      && studio.getWorkbookRevision(request.unitId) === revision && studio.currentUserId === request.expectedUserId
      && studio.editor.history.captureSavepoint(request.unitId).generation === request.expectedHistoryGeneration
  }
  function requested(value: SheetTableSelectorRequest): void {
    const state = options.state(), studio = state.studio
    if (!studio || state.blocked || open.value || !state.unitId || state.unitId !== value.unitId || state.sheetId !== value.sheetId) return
    const model = studio.getWorkbookModel(value.unitId)
    if (!model) return
    const owner = { studio, request: cloneModel(value), generation: sequence, model }
    if (!current(owner)) return
    error.value = ''; draft.value = formatValidationRange(value.range); picking.value = false
    pending.value = owner; closeOwner = undefined; closeFocus = undefined; open.value = true
  }
  function openResize(tableId: string): boolean {
    const { active, blocked, studio, unitId, sheetId, userId } = options.state()
    if (!active || blocked || !studio || !unitId || studio.isDisposed || studio.isReadOnly || open.value || stopped) return false
    const model = studio.getWorkbookModel(unitId), table = model?.tables?.find(item => item.sheetId === sheetId && item.id === tableId)
    if (!model || !table || studio.getCommandDisabledReasons(SHEET_TABLE_CONFIG_COMMAND, unitId).length) return false
    const owner: SheetTableDialogOwner = { studio, model, generation: sequence,
      resize: { tableId, selection: JSON.stringify(studio.getSelectionState(unitId, sheetId)) },
      request: { requestId: `resize-${++pickerGeneration.value}`, unitId, sheetId, range: { ...table.range },
        expectedRevision: studio.getWorkbookRevision(unitId), expectedHistoryGeneration: studio.editor.history.captureSavepoint(unitId).generation,
        expectedUserId: userId } }
    if (!current(owner)) return false
    draft.value = formatValidationRange(table.range); error.value = ''; closeOwner = undefined; closeFocus = undefined
    pending.value = owner; picking.value = true; open.value = true
    return true
  }
  function cancel(): void {
    auxiliary.value = undefined; auxiliaryError.value = ''
    closeOwner = pending.value
    closeFocus = typeof document === 'undefined' ? undefined : document.activeElement
    open.value = false; picking.value = false; pending.value = undefined; error.value = ''
  }
  function afterClose(): void {
    const owner = closeOwner, origin = closeFocus; closeOwner = undefined; closeFocus = undefined
    if (!owner) return
    const dialog = origin?.closest('[role="dialog"]')
    void nextTick(() => {
      const document = origin?.ownerDocument, focused = document?.activeElement
      if (focused && focused !== origin && focused !== document?.body && focused !== document?.documentElement && !dialog?.contains(focused)) return
      if (!open.value && !pending.value && current(owner) && options.canRestoreFocus()) options.focus()
    })
  }
  function confirm(range: string): boolean {
    const owner = pending.value
    if (!owner || auxiliary.value !== undefined || !open.value || options.state().blocked) return false
    try {
      if (!current(owner) || owner.studio.getWorkbookModel(owner.request.unitId) !== owner.model) throw new Error('表格目标已更改，请关闭后重新选择范围。')
      const validation = readDraftRange(owner, range.trim()).message
      if (validation) { error.value = validation; return false }
      const { requestId: _requestId, ...command } = owner.request
      const resize = owner.resize
      const assertResize = () => {
        if (!resize || pending.value !== owner || !open.value || !current(owner) || options.state().blocked
          || owner.studio.getCommandDisabledReasons(SHEET_TABLE_CONFIG_COMMAND, command.unitId).length
          || JSON.stringify(owner.studio.getSelectionState(command.unitId, command.sheetId)) !== resize.selection) {
          throw new Error('工作表、表格选区或权限已更改，请重新选择范围。')
        }
      }
      const resizeRange = resize ? readDraftRange(owner, range.trim()).range : undefined
      if (resize) {
        assertResize()
        if (!resizeRange) return false
        if (sheetRangesEqual(resizeRange, owner.request.range)) { cancel(); return true }
      }
      const changed = resize ? owner.studio.executeCommandSync(SHEET_TABLE_CONFIG_COMMAND, bindWorkbookCommandGuard({
        tableId: resize.tableId, unitId: command.unitId, sheetId: command.sheetId, host: 'workbench' as const,
        expectedRevision: command.expectedRevision, expectedHistoryGeneration: command.expectedHistoryGeneration,
        expectedUserId: command.expectedUserId, updateRange: { newRange: resizeRange },
      }, assertResize)) : owner.studio.executeCommandSync(SHEET_TABLE_COMMANDS.add, { ...command, range, host: 'workbench' })
      if (!changed) return false
      const model = owner.studio.getWorkbookModel(owner.request.unitId)
      if (!model) { if (pending.value === owner) { cancel(); closeOwner = undefined }; return true }
      const completed = { ...owner, model,
        request: { ...owner.request, expectedRevision: owner.request.expectedRevision + 1 } }
      if (pending.value !== owner || !current(completed)) {
        if (pending.value === owner) { cancel(); closeOwner = undefined }
        return true
      }
      options.refresh(owner.studio, owner.request.unitId)
      if (pending.value !== owner || !current(completed)) {
        if (pending.value === owner) { cancel(); closeOwner = undefined }
        return true
      }
      closeOwner = completed
      closeFocus = typeof document === 'undefined' ? undefined : document.activeElement
      open.value = false; picking.value = false; pending.value = undefined; error.value = ''
      return true
    } catch (cause) { if (pending.value === owner) error.value = cause instanceof Error ? cause.message : '无法创建表格。'; return false }
  }
  function openSelector(): boolean {
    const state = options.state(), studio = state.studio
    if (!studio || !state.unitId || !state.active || state.blocked || open.value) return false
    return studio.executeCommandSync(SHEET_TABLE_COMMANDS.openSelector, { unitId: state.unitId, sheetId: state.sheetId,
      ranges: cloneModel([...state.ranges]), host: 'workbench' })
  }
  const canSubmit = computed(() => {
    const owner = pending.value
    return !!(owner && !options.state().blocked && current(owner)
      && !owner.studio.getCommandDisabledReasons(owner.resize ? SHEET_TABLE_CONFIG_COMMAND : SHEET_TABLE_COMMANDS.add, owner.request.unitId).length)
  })
  function readDraftRange(owner: SheetTableDialogOwner, text: string): { range?: CellRange; message: string } {
    const workbook = owner.studio.getWorkbookModel(owner.request.unitId)
    const sheet = workbook?.sheets.find(item => item.id === owner.request.sheetId)
    if (!sheet || !workbook) return { message: '表格目标已关闭。' }
    if (owner.resize) {
      const table = workbook.tables?.find(item => item.id === owner.resize?.tableId && item.sheetId === sheet.id)
      if (!table) return { message: '表格已删除。' }
      const result = sheetTableResizeDraft(workbook, table, text)
      return { range: result.range, message: result.error ?? '' }
    }
    try {
      const range = sheetTableCreationRange(sheet, text)
      const intersects = (candidate: CellRange) => range.startRow <= candidate.endRow && range.endRow >= candidate.startRow
        && range.startCol <= candidate.endCol && range.endCol >= candidate.startCol
      const message = sheet.mergedRanges.some(intersects) ? '表格范围不能覆盖合并单元格。'
        : workbook.tables?.some(table => table.sheetId === sheet.id && intersects(table.range)) ? '表格范围不能与现有表格重叠。'
          : range.startRow === range.endRow ? '表格范围至少需要两行。' : ''
      return { range, message }
    } catch (cause) { return { message: cause instanceof Error ? cause.message : '表格范围无效。' } }
  }
  const rangeText = computed(() => (auxiliary.value ?? draft.value).trim())
  const draftRange = computed(() => pending.value && rangeText.value ? readDraftRange(pending.value, rangeText.value) : undefined)
  function openAuxiliary() {
    if (!open.value || !canSubmit.value || auxiliary.value !== undefined) return
    pickerGeneration.value++
    auxiliaryError.value = ''
    auxiliary.value = draft.value
    picking.value = true
  }
  function closeAuxiliary(accept: boolean) {
    const owner = pending.value
    if (auxiliary.value === undefined) return
    let commitResize = false
    if (accept) {
      if (!owner || !current(owner) || !canSubmit.value) return
      const result = readDraftRange(owner, auxiliary.value.trim())
      if (!result.range || result.message) { auxiliaryError.value = result.message; return }
      commitResize = !!owner.resize && !sheetRangesEqual(result.range, owner.request.range)
      draft.value = formatValidationRange(result.range)
      error.value = ''
    }
    pickerGeneration.value++
    auxiliary.value = undefined
    auxiliaryError.value = ''
    picking.value = false
    if (commitResize && pending.value === owner) confirm(draft.value)
  }
  const validation = computed(() => draftRange.value?.message ?? '')
  function updateDraft(value: string): void {
    if (!open.value || !canSubmit.value) return
    // A manually edited reference supersedes any still-captured pointer gesture.
    pickerGeneration.value++
    writeDraft(value)
  }
  function writeDraft(value: string): void {
    if (auxiliary.value !== undefined) { auxiliary.value = value; auxiliaryError.value = ''; return }
    draft.value = value; error.value = ''
  }
  function beginPick(): void { if (open.value && canSubmit.value) picking.value = true }
  function stopPick(): void { pickerGeneration.value++; picking.value = false }
  function targetOwner(owner: SheetTableDialogOwner): string { return `sheet-table-range:${owner.request.requestId}${pickerGeneration.value ? `:${pickerGeneration.value}` : ''}` }
  const rangeCanvas = computed<SheetFormulaReferenceCanvasState | undefined>(() => {
    const owner = pending.value, range = draftRange.value?.range
    if (!owner || !open.value || !picking.value || !canSubmit.value) return undefined
    const id = targetOwner(owner)
    return { owner: id, guides: range ? [{ source: 0, range: {
      startRow: range.startRow, endRow: range.endRow, startColumn: range.startCol, endColumn: range.endCol,
    } }] : [], replacing: 0, canSelect: () => pending.value === owner && open.value && picking.value && canSubmit.value && id === targetOwner(owner),
      onPreview: value => pickRange(id, value) }
  })
  function pickRange(id: string, range: GridRange): void {
    const owner = pending.value
    if (!owner || !open.value || !picking.value || !canSubmit.value || id !== targetOwner(owner)) return
    // A drag started in the main input opens the same helper as the range button.
    // Keep its owner until pointer-up so intermediate moves cannot overwrite the parent.
    if (auxiliary.value === undefined) auxiliary.value = draft.value
    writeDraft(formatValidationRange({ startRow: range.startRow, endRow: range.endRow, startCol: range.startColumn, endCol: range.endColumn }))
  }
  watch(() => options.state().studio, studio => { subscription?.dispose(); subscription = studio?.events.addEvent('SheetTableSelectorRequested', requested) }, { immediate: true, flush: 'sync' })
  watch(() => { const state = options.state(); return [state.studio, state.unitId, state.sheetId, state.active, state.userId] as const }, (state, previous) => {
    if (previous && state.some((value, index) => value !== previous[index])) { sequence++; cancel(); closeOwner = undefined }
  }, { flush: 'sync' })
  onScopeDispose(() => { stopped = true; sequence++; subscription?.dispose(); cancel(); closeOwner = undefined })
  return { open, openResize, request, error, draft, auxiliary, auxiliaryError, openAuxiliary, closeAuxiliary, validation, picking, rangeCanvas, canSubmit, beginPick, stopPick, pickRange,
    updateDraft, openSelector, confirm, cancel, afterClose }
}
