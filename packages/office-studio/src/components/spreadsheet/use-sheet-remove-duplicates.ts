import { computed, nextTick, onBeforeUnmount, ref, shallowRef, watch } from 'vue'
import type { OfficeStudio } from '../../api/office-studio.ts'
import type { CellRange } from '../../domain/model.ts'
import { sheetDataQuery } from '../../api/sheet-data-query.ts'
import { bindWorkbookCommandGuard } from '../../api/workbook-command-guards.ts'
import { normalizeSheetCommandRange, sheetRangesEqual } from '../../features/sheet-workbench/sheet-range-command.ts'
import { sheetDataRegion } from '../../features/sheet-workbench/sheet-data-region.ts'
import { sheetRemoveDuplicatesScope, sheetDuplicateDisplayText, suggestSheetDuplicateHeader, type SheetRemoveDuplicatesOptions, type SheetRemoveDuplicatesResult } from '../../features/sheet-workbench/sheet-remove-duplicates.ts'
import { OPEN_SHEET_REMOVE_DUPLICATES_OPERATION, registerSheetRemoveDuplicatesEditor } from '../../api/sheet-remove-duplicates-editors.ts'
import { SHEET_REMOVE_DUPLICATES_COMMAND, bindSheetRemoveDuplicatesRuntime } from '../../api/sheet-remove-duplicates-commands.ts'

interface State { studio?: OfficeStudio; unitId?: string; sheetId: string; userId: string; active: boolean; blocked: boolean; ranges: CellRange[] }
export interface SheetRemoveDuplicatesRequest {
  range: CellRange
  expanded?: CellRange
  table: boolean
  hasHeader: boolean
  expandedHasHeader: boolean
  headers: Record<number, string>
  expandedHeaders: Record<number, string>
}
interface Owner extends SheetRemoveDuplicatesRequest { studio: OfficeStudio; unitId: string; sheetId: string; userId: string; revision: number; selection: CellRange; current(): void }
export function useSheetRemoveDuplicates(options: {
  state(): State
  refresh(studio: OfficeStudio, unitId: string, current: () => boolean): void
  focus(): void
  notify(message: string, success?: boolean): void
}) {
  const request = shallowRef<Owner>(), busy = ref(false), progress = ref(0)
  let controller: AbortController | undefined, generation = 0
  const currentHost = (owner: Owner) => {
    const state = options.state()
    return state.studio === owner.studio && state.unitId === owner.unitId && state.sheetId === owner.sheetId && state.userId === owner.userId
      && state.active && !state.blocked && state.ranges.length === 1 && !!state.ranges[0] && sheetRangesEqual(state.ranges[0], owner.selection)
  }
  const close = (restore = true) => {
    const owner = request.value
    generation++; controller?.abort(); controller = undefined; request.value = undefined; busy.value = false; progress.value = 0
    if (restore && owner && currentHost(owner)) void nextTick(() => { if (currentHost(owner)) options.focus() })
  }
  const canOpen = computed(() => {
    const state = options.state(), range = state.ranges[0]
    if (!state.studio || !state.unitId || !state.active || state.blocked || state.ranges.length !== 1 || !range || busy.value) return false
    try {
      const query = sheetDataQuery(state.studio, state.unitId, state.sheetId), model = state.studio.getWorkbookModel(state.unitId)!
      const scope = sheetRemoveDuplicatesScope(model, query.sheet, range)
      state.studio.assertCanViewRange(state.unitId, state.sheetId, scope.range); state.studio.assertCanEditRange(state.unitId, state.sheetId, scope.range)
      query.access.assertCurrent?.(); return true
    } catch { return false }
  })
  const editable = computed(() => {
    const owner = request.value
    if (!owner || !currentHost(owner)) return false
    try { owner.current(); return true } catch { return false }
  })
  const open = () => {
    const state = options.state()
    if (!state.studio || !state.unitId || !canOpen.value || request.value) return false
    return state.studio.executeCommandSync(OPEN_SHEET_REMOVE_DUPLICATES_OPERATION, { unitId: state.unitId, sheetId: state.sheetId, range: { ...state.ranges[0]! } })
  }
  watch([() => options.state().studio, () => options.state().unitId] as const, ([studio, unitId], _previous, cleanup) => {
    if (!studio || !unitId) return
    const registration = registerSheetRemoveDuplicatesEditor(studio, unitId, {
      open: input => {
        const state = options.state(), selection = state.ranges[0]
        if (!canOpen.value || request.value || state.studio !== studio || input.unitId !== unitId || input.sheetId !== state.sheetId
          || !selection || !input.range || !sheetRangesEqual(normalizeSheetCommandRange(input.range), selection)) return false
        const query = sheetDataQuery(studio, unitId, state.sheetId), model = studio.getWorkbookModel(unitId)!, revision = studio.getWorkbookRevision(unitId)
        if (input.expectedRevision !== undefined && revision !== input.expectedRevision) return false
        const scope = sheetRemoveDuplicatesScope(model, query.sheet, selection, input)
        query.access.assertReadable?.(scope.range); query.access.assertCurrent?.()
        let expanded: CellRange | undefined
        if (!scope.tableId) {
          // Permission failures during discovery must not reveal adjacent protected values.
          try { const region = sheetDataRegion(query.sheet, selection, undefined, query.access)
            studio.assertCanEditRange(unitId, state.sheetId, region)
            sheetRemoveDuplicatesScope(model, query.sheet, region)
            if (!sheetRangesEqual(region, selection)) expanded = region
          } catch { query.access.assertCurrent?.() }
        }
        const readHeaders = (range: CellRange) => {
          query.access.assertReadable?.(range); query.access.assertCurrent?.()
          const result: Record<number, string> = {}
          for (let column = range.startCol; column <= range.endCol; column++) result[column] = sheetDuplicateDisplayText(model, query.sheet, range.startRow, column, studio.regionalSettings.region.value).slice(0, 256)
          return result
        }
        const owner: Owner = { studio, unitId, sheetId: state.sheetId, userId: state.userId, revision, selection: { ...selection },
          range: scope.range, expanded, table: !!scope.tableId, hasHeader: scope.tableId ? scope.hasHeader : input.hasHeader ?? suggestSheetDuplicateHeader(query.sheet, scope.range),
          expandedHasHeader: expanded ? suggestSheetDuplicateHeader(query.sheet, expanded) : false,
          headers: readHeaders(scope.range), expandedHeaders: expanded ? readHeaders(expanded) : {}, current: () => {
            if (!currentHost(owner)) throw new Error('删除重复项的文档、选区或输入状态已改变。')
            query.access.assertCurrent?.(); studio.assertCanViewRange(unitId, state.sheetId, scope.range); studio.assertCanEditRange(unitId, state.sheetId, scope.range)
            query.access.assertCurrent?.()
          } }
        owner.current(); request.value = owner; return true
      }, release: () => close(false),
    })
    cleanup(registration.dispose)
  }, { immediate: true, flush: 'sync' })
  // Observe the owner too: opening and retiring within one tick can leave editable false.
  watch([request, editable, busy], ([_request, valid, working]) => { const owner = request.value; if (owner && !valid && (!working || !currentHost(owner))) close(false) }, { flush: 'post' })
  async function submit(settings: SheetRemoveDuplicatesOptions, expand: boolean) {
    const owner = request.value
    if (!owner || busy.value || !editable.value) return
    const turn = ++generation
    controller = new AbortController(); busy.value = true; progress.value = 0
    const current = () => { if (turn !== generation || request.value !== owner || controller?.signal.aborted) throw new Error('删除重复项已取消。'); owner.current() }
    try {
      current()
      const input = bindWorkbookCommandGuard(bindSheetRemoveDuplicatesRuntime({ ...settings, unitId: owner.unitId, sheetId: owner.sheetId,
        range: expand && owner.expanded ? owner.expanded : owner.range, expectedRevision: owner.revision }, {
        signal: controller.signal, onProgress: event => { if (turn === generation) progress.value = event.ratio },
      }), current)
      const result = await owner.studio.executeCommand<typeof input, SheetRemoveDuplicatesResult | false>(SHEET_REMOVE_DUPLICATES_COMMAND, input)
      if (turn !== generation || !currentHost(owner)) return
      options.refresh(owner.studio, owner.unitId, () => currentHost(owner))
      if (result && typeof result === 'object') options.notify(`已删除 ${result.removedCount} 行重复记录，保留 ${result.remainingCount} 行。`, true)
      close()
    } catch (error) {
      if (turn === generation && !controller?.signal.aborted) options.notify(error instanceof Error ? error.message : '删除重复项失败。')
    } finally { if (turn === generation) { busy.value = false; controller = undefined } }
  }
  onBeforeUnmount(() => close(false))
  return { request, busy, progress, canOpen, editable, open, close, submit }
}
