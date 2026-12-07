import { computed, nextTick, onBeforeUnmount, ref, shallowRef, watch } from 'vue'
import type { OfficeStudio } from '../../api/office-studio.ts'
import type { CellRange } from '../../domain/model.ts'
import type { GoalSeekAction, GoalSeekOptions, GoalSeekProgress } from '../../compute/goal-seek-protocol.ts'
import type { SheetGoalSeekResult } from '../../features/sheet-workbench/sheet-goal-seek-service.ts'
import { SHEET_GOAL_SEEK_COMMAND, bindSheetGoalSeekRuntime } from '../../api/sheet-goal-seek-commands.ts'
import { OPEN_SHEET_GOAL_SEEK_OPERATION, registerSheetGoalSeekEditor } from '../../api/sheet-goal-seek-editors.ts'
import { sheetDataQuery } from '../../api/sheet-data-query.ts'
import { bindWorkbookCommandGuard } from '../../api/workbook-command-guards.ts'
import { parseSheetA1Range, splitSheetA1Reference } from '../../features/sheet-workbench/sheet-a1-reference.ts'
import { readChartSheet } from '../../features/charts/chart-sheet-model.ts'
import { normalizeSheetCommandRange } from '../../features/sheet-workbench/sheet-range-command.ts'

interface State { studio?: OfficeStudio; unitId?: string; sheetId: string; userId: string; active: boolean; blocked: boolean; ranges: CellRange[] }
export interface SheetGoalSeekRequest { formulaReference: string }
interface Owner extends SheetGoalSeekRequest { studio: OfficeStudio; unitId: string; sheetId: string; userId: string; revision: number; current(): void }
export type GoalSeekPicker = 'formula' | 'changing'
export interface GoalSeekForm { formulaReference: string; changingReference: string; targetValue: number; tolerance: number; maxIterations: number }
function reference(name: string, row: number, column: number): string {
  let label = '', value = column + 1
  while (value > 0) { value--; label = String.fromCharCode(65 + value % 26) + label; value = Math.floor(value / 26) }
  return `'${name.replaceAll("'", "''")}'!${label}${row + 1}`
}
export function useSheetGoalSeek(options: { state(): State; refresh(studio: OfficeStudio, unitId: string, current: () => boolean): void;
  focus(): void; notify(message: string, success?: boolean): void }) {
  const request = shallowRef<Owner>(), busy = ref(false), progress = shallowRef<GoalSeekProgress>(), awaitingAcceptance = ref(false)
  const picking = ref<GoalSeekPicker>(), picked = shallowRef<{ field: GoalSeekPicker; reference: string }>()
  let controller: AbortController | undefined, control: ((action: GoalSeekAction) => boolean) | undefined, accept: ((accepted: boolean) => void) | undefined, generation = 0
  const currentHost = (owner: Owner) => {
    const state = options.state()
    return state.studio === owner.studio && state.unitId === owner.unitId && state.userId === owner.userId && state.active && !state.blocked
  }
  const close = (restore = true) => {
    const owner = request.value
    generation++; controller?.abort(); accept?.(false); accept = undefined; control = undefined; controller = undefined
    request.value = undefined; busy.value = false; progress.value = undefined; awaitingAcceptance.value = false; picking.value = undefined
    if (restore && owner && currentHost(owner)) void nextTick(() => { if (currentHost(owner)) options.focus() })
  }
  const canOpen = computed(() => {
    const state = options.state(), range = state.ranges[0]
    if (!state.studio || !state.unitId || !state.active || state.blocked || busy.value || state.ranges.length !== 1 || !range
      || range.startRow !== range.endRow || range.startCol !== range.endCol) return false
    try {
      const query = sheetDataQuery(state.studio, state.unitId, state.sheetId)
      if (readChartSheet(query.sheet)) return false
      query.access.assertReadable?.(range); query.access.assertCurrent?.(); return true
    } catch { return false }
  })
  const editable = computed(() => { const owner = request.value; if (!owner || !currentHost(owner)) return false
    try { owner.current(); return true } catch { return false } })
  const open = () => { const state = options.state()
    if (!state.studio || !state.unitId || !canOpen.value || request.value) return false
    return state.studio.executeCommandSync(OPEN_SHEET_GOAL_SEEK_OPERATION, { unitId: state.unitId, sheetId: state.sheetId, range: { ...state.ranges[0]! } })
  }
  watch([() => options.state().studio, () => options.state().unitId] as const, ([studio, unitId], _previous, cleanup) => {
    if (!studio || !unitId) return
    const registration = registerSheetGoalSeekEditor(studio, unitId, { open: input => {
      const state = options.state(), range = input.range
      if (!canOpen.value || request.value || input.unitId !== unitId || input.sheetId !== state.sheetId || !range) return false
      const query = sheetDataQuery(studio, unitId, state.sheetId), selected = normalizeSheetCommandRange(range)
      const owner: Owner = { studio, unitId, sheetId: state.sheetId, userId: state.userId, revision: studio.getWorkbookRevision(unitId),
        formulaReference: reference(query.sheet.name, selected.startRow, selected.startCol), current: () => {
          if (!currentHost(owner)) throw new Error('单变量求解的工作簿、用户或编辑状态已更改。')
          query.access.assertCurrent?.()
        } }
      owner.current(); request.value = owner; picked.value = undefined; return true
    }, release: () => close(false) })
    cleanup(registration.dispose)
  }, { immediate: true, flush: 'sync' })
  // Observe the owner too: opening and retiring within one tick can leave editable false.
  watch([request, editable, busy], ([_request, valid, working]) => { const owner = request.value
    if (owner && !valid && (!working || !currentHost(owner))) close(false)
  }, { flush: 'post' })
  function pick(field: GoalSeekPicker) { if (!busy.value && editable.value) { picking.value = field; void nextTick(options.focus) } }
  function finishPick() {
    const owner = request.value, field = picking.value, state = options.state(), range = state.ranges[0]
    if (!owner || !field) return
    try {
      owner.current()
      if (!range || state.ranges.length !== 1 || range.startRow !== range.endRow || range.startCol !== range.endCol) throw new Error('请选择一个单元格。')
      const query = sheetDataQuery(owner.studio, owner.unitId, state.sheetId)
      query.access.assertReadable?.(range); query.access.assertCurrent?.()
      if (readChartSheet(query.sheet)) throw new Error('请选择普通工作表中的单元格。')
      picked.value = { field, reference: reference(query.sheet.name, range.startRow, range.startCol) }; picking.value = undefined
    } catch (error) { options.notify(error instanceof Error ? error.message : '范围无效。') }
  }
  async function submit(form: GoalSeekForm) {
    const owner = request.value
    if (!owner || busy.value || !editable.value) return
    const turn = ++generation
    controller = new AbortController(); busy.value = true; progress.value = undefined
    const current = () => { if (generation !== turn || controller?.signal.aborted || request.value !== owner) throw new Error('单变量求解已取消。'); owner.current() }
    try {
      current()
      const address = (text: string) => {
        const parsed = splitSheetA1Reference(text), workbook = owner.studio.getWorkbookModel(owner.unitId)!
        const sheet = workbook.sheets.find(sheet => parsed.sheetName === undefined ? sheet.id === owner.sheetId : sheet.name === parsed.sheetName)
        if (!sheet) throw new Error('指定工作表不存在。')
        const range = parseSheetA1Range(parsed.reference, sheet)
        if (range.startRow !== range.endRow || range.startColumn !== range.endColumn) throw new Error('公式格和可变格都必须只有一个单元格。')
        return { sheetId: sheet.id, row: range.startRow, column: range.startColumn }
      }
      const settings: GoalSeekOptions = { formulaCell: address(form.formulaReference), changingCell: address(form.changingReference),
        targetValue: form.targetValue, tolerance: form.tolerance, maxIterations: form.maxIterations }
      const input = bindWorkbookCommandGuard(bindSheetGoalSeekRuntime({ ...settings, unitId: owner.unitId, expectedRevision: owner.revision }, {
        signal: controller.signal, onProgress: state => { if (generation === turn) progress.value = state },
        onControl: handler => { control = handler }, accept: output => {
          current(); progress.value = { ...output.state, paused: false }; awaitingAcceptance.value = true
          return new Promise<boolean>(resolve => { accept = resolve })
        },
      }), current)
      const result = await owner.studio.executeCommand<typeof input, SheetGoalSeekResult | false>(SHEET_GOAL_SEEK_COMMAND, input)
      if (generation !== turn || !currentHost(owner)) return
      options.refresh(owner.studio, owner.unitId, () => currentHost(owner))
      if (result && result.accepted) options.notify('单变量求解结果已应用，可通过撤销恢复。', true)
      close()
    } catch (error) { if (generation === turn && !controller?.signal.aborted) options.notify(error instanceof Error ? error.message : '单变量求解失败。') }
    finally { if (generation === turn) { busy.value = false; controller = undefined; control = undefined; awaitingAcceptance.value = false } }
  }
  function action(value: GoalSeekAction) { try { control?.(value) } catch (error) { options.notify(error instanceof Error ? error.message : '求解已结束。'); close() } }
  function acceptResult() { awaitingAcceptance.value = false; const resolve = accept; accept = undefined; resolve?.(true) }
  onBeforeUnmount(() => close(false))
  return { request, busy, progress, awaitingAcceptance, canOpen, editable, open, close, submit, action, acceptResult, picking, picked, pick, finishPick }
}
