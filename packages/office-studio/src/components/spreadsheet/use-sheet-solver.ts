import { solverFormOptions, solverOptionsForm, type SolverForm } from '../../features/sheet-workbench/sheet-solver-form.ts'
import { readSheetSolverSettings } from '../../features/sheet-workbench/sheet-solver-persistence.ts'
import { computed, nextTick, onBeforeUnmount, ref, shallowRef, watch } from 'vue'
import type { OfficeStudio } from '../../api/office-studio.ts'
import type { CellRange } from '../../domain/model.ts'
import type { SolverAction, SolverProgress } from '../../compute/solver-protocol.ts'
import type { SheetSolverResult } from '../../features/sheet-workbench/sheet-solver-service.ts'
import { SHEET_SOLVER_COMMAND, SHEET_SOLVER_SETTINGS_COMMAND, SHEET_SOLVER_RESET_COMMAND, bindSheetSolverRuntime } from '../../api/sheet-solver-commands.ts'
import { OPEN_SHEET_SOLVER_OPERATION, registerSheetSolverEditor } from '../../api/sheet-solver-editors.ts'
import { sheetDataQuery } from '../../api/sheet-data-query.ts'
import { bindWorkbookCommandGuard } from '../../api/workbook-command-guards.ts'
import { readChartSheet } from '../../features/charts/chart-sheet-model.ts'
import { normalizeSheetCommandRange } from '../../features/sheet-workbench/sheet-range-command.ts'

interface State { studio?: OfficeStudio; unitId?: string; sheetId: string; userId: string; active: boolean; blocked: boolean; ranges: CellRange[] }
export interface SheetSolverRequest { objectiveReference: string; form?: SolverForm; importDiagnostic?: string }
interface Owner extends SheetSolverRequest { studio: OfficeStudio; unitId: string; sheetId: string; userId: string; revision: number; current(): void }
export type SolverPicker = 'objective' | 'changing' | `left:${number}` | `right:${number}`

function reference(name: string, row: number, column: number): string {
  let label = '', value = column + 1
  while (value > 0) { value--; label = String.fromCharCode(65 + value % 26) + label; value = Math.floor(value / 26) }
  return `'${name.replaceAll("'", "''")}'!${label}${row + 1}`
}
export function useSheetSolver(options: { state(): State; refresh(studio: OfficeStudio, unitId: string, current: () => boolean): void;
  focus(): void; notify(message: string, success?: boolean): void }) {
  const request = shallowRef<Owner>(), busy = ref(false), progress = shallowRef<SolverProgress>(), awaitingAcceptance = ref(false)
  const picking = ref<SolverPicker>(), picked = shallowRef<{ field: SolverPicker; reference: string }>()
  let controller: AbortController | undefined, control: ((action: SolverAction) => boolean) | undefined, accept: ((accepted: boolean) => void) | undefined, generation = 0
  let returnToParameters = false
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
    return state.studio.executeCommandSync(OPEN_SHEET_SOLVER_OPERATION, { unitId: state.unitId, sheetId: state.sheetId, range: { ...state.ranges[0]! } })
  }
  watch([() => options.state().studio, () => options.state().unitId] as const, ([studio, unitId], _previous, cleanup) => {
    if (!studio || !unitId) return
    const registration = registerSheetSolverEditor(studio, unitId, { open: input => {
      const state = options.state(), range = input.range
      if (!canOpen.value || request.value || input.unitId !== unitId || input.sheetId !== state.sheetId || !range) return false
      const query = sheetDataQuery(studio, unitId, state.sheetId), selected = normalizeSheetCommandRange(range)
      const owner: Owner = { studio, unitId, sheetId: state.sheetId, userId: state.userId, revision: studio.getWorkbookRevision(unitId),
        objectiveReference: reference(query.sheet.name, selected.startRow, selected.startCol), current: () => {
          if (!currentHost(owner)) throw new Error('规划求解的工作簿、用户或编辑状态已更改。')
          query.access.assertCurrent?.()
        } }
      owner.current();
      try {
        const book = studio.getWorkbookModel(unitId)!, saved = readSheetSolverSettings(book, state.sheetId)
        if (saved) owner.form = solverOptionsForm(book, saved)
      } catch (error) { owner.importDiagnostic = error instanceof Error ? error.message : '导入的规划求解参数无法读取。' }
      request.value = owner; picked.value = undefined; return true
    }, release: () => close(false) })
    cleanup(registration.dispose)
  }, { immediate: true, flush: 'sync' })
  // Observe the owner too: opening and retiring within one tick can leave editable false.
  watch([request, editable, busy], ([_request, valid, working]) => { const owner = request.value
    if (owner && !valid && (!working || !currentHost(owner))) close(false)
  }, { flush: 'post' })
  function pick(field: SolverPicker) { if (!busy.value && editable.value) { picking.value = field; void nextTick(options.focus) } }
  function finishPick() {
    const owner = request.value, field = picking.value, state = options.state(), range = state.ranges[0]
    if (!owner || !field) return
    try {
      owner.current()
      if (!range || state.ranges.length !== 1 || field === 'objective' && (range.startRow !== range.endRow || range.startCol !== range.endCol)) throw new Error('请选择一个单元格。')
      const query = sheetDataQuery(owner.studio, owner.unitId, state.sheetId)
      query.access.assertReadable?.(range); query.access.assertCurrent?.()
      if (readChartSheet(query.sheet)) throw new Error('请选择普通工作表中的单元格。')
      picked.value = { field, reference: reference(query.sheet.name, range.startRow, range.startCol) + (range.startRow === range.endRow && range.startCol === range.endCol ? '' : ':' + reference(query.sheet.name, range.endRow, range.endCol).split('!').at(-1)) }; picking.value = undefined
    } catch (error) { options.notify(error instanceof Error ? error.message : '范围无效。') }
  }
  async function submit(form: SolverForm) {
    const owner = request.value
    if (!owner || busy.value || !editable.value) return
    const turn = ++generation
    controller = new AbortController(); busy.value = true; progress.value = undefined; returnToParameters = false
    const current = () => { if (generation !== turn || controller?.signal.aborted || request.value !== owner) throw new Error('规划求解已取消。'); owner.current() }
    try {
      current()
      const settings = solverFormOptions(owner.studio.getWorkbookModel(owner.unitId)!, owner.sheetId, form)
      const input = bindWorkbookCommandGuard(bindSheetSolverRuntime({ ...settings, unitId: owner.unitId, expectedRevision: owner.revision }, {
        signal: controller.signal, saveSettingsOnDecline: true,
        timeoutMs: 24 * 60 * 60 * 1000, onProgress: state => { if (generation === turn) progress.value = state },
        onControl: handler => { control = handler }, accept: output => {
          current(); progress.value = { ...output.state, paused: false }; awaitingAcceptance.value = true
          return new Promise<boolean>(resolve => { accept = resolve })
        },
      }), current)
      const result = await owner.studio.executeCommand<typeof input, SheetSolverResult | false>(SHEET_SOLVER_COMMAND, input)
      if (generation !== turn || !currentHost(owner)) return
      options.refresh(owner.studio, owner.unitId, () => currentHost(owner))
      if (result && result.accepted) options.notify('规划求解结果已应用，可通过撤销恢复。', true)
      if (returnToParameters && result) {
        const query = sheetDataQuery(owner.studio, owner.unitId, owner.sheetId)
        owner.revision = owner.studio.getWorkbookRevision(owner.unitId)
        owner.current = () => { if (!currentHost(owner)) throw new Error('规划求解宿主已更改。'); query.access.assertCurrent?.() }
        request.value = { ...owner }
        progress.value = undefined; picked.value = undefined
      } else close()
    } catch (error) { if (generation === turn && !controller?.signal.aborted) options.notify(error instanceof Error ? error.message : '规划求解失败。') }
    finally { if (generation === turn) { busy.value = false; controller = undefined; control = undefined; awaitingAcceptance.value = false } }
  }
  function action(value: SolverAction) { try { control?.(value) } catch (error) { options.notify(error instanceof Error ? error.message : '求解已结束。'); close() } }
  function finishResult(accepted: boolean, reopen = false) {
    returnToParameters = reopen; awaitingAcceptance.value = false; const resolve = accept; accept = undefined; resolve?.(accepted)
  }
  function acceptResult() { finishResult(true) }
  function saveAndClose(form: SolverForm, reset = false) {
    const owner = request.value
    if (!owner || busy.value || !editable.value) return
    try {
      owner.current()
      // An untouched new dialog has no complete model to persist.
      if (!form.objectiveReference.trim() || !form.changingReference.trim()) {
        if (reset) {
          owner.studio.executeCommandSync(SHEET_SOLVER_RESET_COMMAND, bindWorkbookCommandGuard({ unitId: owner.unitId, sheetId: owner.sheetId,
            range: { startRow: 0, endRow: 0, startCol: 0, endCol: 0 } }, owner.current))
          if (currentHost(owner)) options.refresh(owner.studio, owner.unitId, () => currentHost(owner))
        }
        close(); return
      }
      const settings = solverFormOptions(owner.studio.getWorkbookModel(owner.unitId)!, owner.sheetId, form)
      const input = bindWorkbookCommandGuard({ ...settings, unitId: owner.unitId, expectedRevision: owner.revision }, owner.current)
      owner.studio.executeCommandSync(SHEET_SOLVER_SETTINGS_COMMAND, input)
      if (currentHost(owner)) options.refresh(owner.studio, owner.unitId, () => currentHost(owner))
      close()
    } catch (error) { options.notify(error instanceof Error ? error.message : '规划求解参数保存失败。') }
  }
  onBeforeUnmount(() => close(false))
  return { request, busy, progress, awaitingAcceptance, canOpen, editable, open, close, submit, action, acceptResult, finishResult, saveAndClose, picking, picked, pick, finishPick }
}
