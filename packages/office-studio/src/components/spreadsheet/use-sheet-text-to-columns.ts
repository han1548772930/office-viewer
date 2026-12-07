import { readChartSheet } from '../../features/charts/chart-sheet-model.ts'
import { computed, nextTick, onBeforeUnmount, ref, shallowRef, watch } from 'vue'
import type { OfficeStudio } from '../../api/office-studio.ts'
import type { CellRange } from '../../domain/model.ts'
import { sheetDataQuery } from '../../api/sheet-data-query.ts'
import { bindWorkbookCommandGuard } from '../../api/workbook-command-guards.ts'
import { normalizeSheetCommandRange } from '../../features/sheet-workbench/sheet-range-command.ts'
import { OPEN_SHEET_TEXT_TO_COLUMNS_OPERATION, registerSheetTextToColumnsEditor } from '../../api/sheet-text-to-columns-editors.ts'
import { SHEET_TEXT_TO_COLUMNS_ASYNC_COMMAND, bindSheetTextToColumnsRuntime, SheetTextToColumnsOverwriteError } from '../../api/sheet-text-to-columns-commands.ts'
import { detectSheetTextToColumnsDelimiter, sheetTextToColumnsCellText, type SheetTextToColumnsOptions } from '../../features/sheet-workbench/sheet-text-to-columns.ts'
import { defaultLocale, getLocale } from '../../features/sheet-workbench/number-format-engine/locale.ts'
import { sheetNumberFormatLocale } from '../../features/sheet-workbench/number-format-render.ts'

interface State { studio?: OfficeStudio; unitId?: string; sheetId: string; userId: string; active: boolean; blocked: boolean; ranges: CellRange[] }
export interface SheetTextToColumnsRequest {
  range: CellRange
  samples: Array<{ row: number; text: string }>
  defaultDelimiter: number
  decimalSeparator: string
  groupSeparator: string
}
interface Owner extends SheetTextToColumnsRequest { studio: OfficeStudio; unitId: string; sheetId: string; userId: string; revision: number; current(): void }
export function useSheetTextToColumns(options: {
  state(): State
  refresh(studio: OfficeStudio, unitId: string, current: () => boolean): void
  focus(): void
  notify(message: string): void
}) {
  const request = shallowRef<Owner>(), busy = ref(false), progress = ref(0), overwriteCount = ref(0)
  let controller: AbortController | undefined, generation = 0
  const sameRange = (a: CellRange | undefined, b: CellRange): boolean => !!a && a.startRow === b.startRow && a.endRow === b.endRow && a.startCol === b.startCol && a.endCol === b.endCol
  const currentHost = (owner: Owner): boolean => {
    const state = options.state()
    return state.studio === owner.studio && state.unitId === owner.unitId && state.sheetId === owner.sheetId && state.userId === owner.userId
      && state.active && !state.blocked && state.ranges.length === 1 && sameRange(state.ranges[0], owner.range)
  }
  const close = (restoreFocus = true) => {
    const owner = request.value
    generation++; controller?.abort(); controller = undefined
    request.value = undefined; busy.value = false; progress.value = 0; overwriteCount.value = 0
    if (restoreFocus && owner && currentHost(owner)) void nextTick(() => { if (currentHost(owner)) options.focus() })
  }
  const canOpen = computed(() => {
    const state = options.state(), range = state.ranges[0]
    if (!state.studio || !state.unitId || !state.active || state.blocked || state.ranges.length !== 1 || !range || range.startCol !== range.endCol || busy.value) return false
    try {
      const { sheet } = sheetDataQuery(state.studio, state.unitId, state.sheetId)
      if (readChartSheet(sheet)) return false
      state.studio.assertCanViewRange(state.unitId, state.sheetId, range)
      state.studio.assertCanEditRange(state.unitId, state.sheetId, range)
      return true
    } catch { return false }
  })
  const editable = computed(() => {
    const owner = request.value
    if (!owner || !currentHost(owner)) return false
    try { owner.current(); return true } catch { return false }
  })
  const open = () => {
    const state = options.state()
    if (!canOpen.value || request.value || !state.studio) return false
    return state.studio.executeCommandSync(OPEN_SHEET_TEXT_TO_COLUMNS_OPERATION, { unitId: state.unitId, sheetId: state.sheetId, range: { ...state.ranges[0]! } })
  }
  watch([() => options.state().studio, () => options.state().unitId] as const, ([studio, unitId], _previous, cleanup) => {
    if (!studio || !unitId) return
    const registration = registerSheetTextToColumnsEditor(studio, unitId, {
      open: input => {
        const state = options.state(), range = state.ranges[0]
        if (!canOpen.value || request.value || state.studio !== studio || input.unitId !== unitId || input.sheetId !== state.sheetId
          || !range || !input.range || !sameRange(normalizeSheetCommandRange(input.range), range)) return false
        const query = sheetDataQuery(studio, unitId, state.sheetId), revision = studio.getWorkbookRevision(unitId)
        if (input.expectedRevision !== undefined && input.expectedRevision !== revision) return false
        query.access.assertReadable?.(range); query.access.assertCurrent?.()
        // A sorted, bounded preview. The complete source is processed and all
        // actual output permissions are checked by the submission command.
        const samples: SheetTextToColumnsRequest['samples'] = []
        for (const key in query.sheet.cells) {
          const cell = query.sheet.cells[key]!
          if (cell.col !== range.startCol || cell.row < range.startRow || cell.row > range.endRow) continue
          const text = sheetTextToColumnsCellText(cell)
          if (text === undefined) continue
          samples.push({ row: cell.row, text: text.length > 4096 ? `${text.slice(0, 4096)}…` : text })
          samples.sort((a, b) => a.row - b.row)
          if (samples.length > 20) samples.pop()
        }
        const locale = getLocale(sheetNumberFormatLocale(studio.regionalSettings.region.value)) ?? defaultLocale
        const owner: Owner = { studio, unitId, sheetId: state.sheetId, userId: state.userId, revision, range: { ...range }, samples,
          decimalSeparator: locale.decimal, groupSeparator: locale.group,
          defaultDelimiter: detectSheetTextToColumnsDelimiter(samples.map(sample => sample.text)), current: () => {
            if (!currentHost(owner)) throw new Error('文本分列的文档、选区或输入状态已改变。')
            query.access.assertCurrent?.(); studio.assertCanViewRange(unitId, state.sheetId, range); studio.assertCanEditRange(unitId, state.sheetId, range)
            query.access.assertCurrent?.()
          } }
        owner.current(); request.value = owner; overwriteCount.value = 0
        return true
      },
      release: () => close(false),
    })
    cleanup(registration.dispose)
  }, { immediate: true, flush: 'sync' })
  // Observe the owner too: opening and retiring within one tick can leave editable false.
  watch([request, editable, busy], ([_request, valid, working]) => { const owner = request.value; if (owner && !valid && (!working || !currentHost(owner))) close(false) }, { flush: 'post' })
  async function submit(settings: SheetTextToColumnsOptions, allowOverwrite: boolean): Promise<void> {
    const owner = request.value
    if (!owner || busy.value || !editable.value) return
    const turn = ++generation
    controller = new AbortController(); busy.value = true; progress.value = 0
    const current = () => { if (turn !== generation || request.value !== owner || controller?.signal.aborted) throw new Error('文本分列已取消。'); owner.current() }
    try {
      current()
      const input = bindWorkbookCommandGuard(bindSheetTextToColumnsRuntime({ ...settings, allowOverwrite, unitId: owner.unitId,
        sheetId: owner.sheetId, range: owner.range, expectedRevision: owner.revision }, {
        signal: controller.signal, onProgress: event => { if (turn === generation) progress.value = event.ratio },
      }), current)
      await owner.studio.executeCommand(SHEET_TEXT_TO_COLUMNS_ASYNC_COMMAND, input)
      if (turn !== generation) return
      options.refresh(owner.studio, owner.unitId, () => currentHost(owner))
      close()
    } catch (error) {
      if (turn !== generation || controller?.signal.aborted) return
      if (error instanceof SheetTextToColumnsOverwriteError) overwriteCount.value = error.count
      else options.notify(error instanceof Error ? error.message : '文本分列失败。')
    } finally { if (turn === generation) { busy.value = false; controller = undefined } }
  }
  onBeforeUnmount(() => close(false))
  return { request, busy, progress, overwriteCount, canOpen, editable, open, close, submit, resetOverwrite: () => { overwriteCount.value = 0 } }
}
