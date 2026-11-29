import { nextTick, onScopeDispose, shallowRef, watch } from 'vue'
import type { OfficeStudio } from '../../api/office-studio.ts'
import { bindWorkbookCommandGuard } from '../../api/workbook-command-guards.ts'
import { assertSheetTableCommandContext } from '../../features/sheet-tables/sheet-table-create.ts'
import { SHEET_TABLE_ROW_COMMANDS, SheetTableRowMergeConfirmationError } from '../../features/sheet-tables/sheet-table-rows.ts'
import { SHEET_TABLE_COLUMN_COMMANDS, SheetTableColumnMergeConfirmationError } from '../../features/sheet-tables/sheet-table-columns.ts'

export const SHEET_TABLE_STRUCTURE_UI_COMMANDS: readonly string[] = [...Object.values(SHEET_TABLE_ROW_COMMANDS), ...Object.values(SHEET_TABLE_COLUMN_COMMANDS)]
interface SheetTableActionState { studio?: OfficeStudio; unitId?: string; sheetId: string; userId: string; active: boolean; blocked: boolean }
interface SheetTableActionOptions {
  state(): SheetTableActionState
  finishEdit(): boolean
  refresh(studio: OfficeStudio, unitId: string, current: () => boolean): void
  focus(): void
  notify(message: string): void
}
export function useSheetTableRowActions(options: SheetTableActionOptions) {
  const pending = shallowRef<{ count: number; confirm(): void }>()
  let generation = 0, disposed = false
  watch(() => { const state = options.state(); return [state.studio, state.unitId, state.sheetId, state.userId, state.active] }, (state, before) => {
    if (before && state.some((value, index) => value !== before[index])) { generation++; pending.value = undefined }
  }, { flush: 'sync' })
  onScopeDispose(() => { disposed = true; generation++; pending.value = undefined })
  function run(commandId: string, raw: unknown): void {
    if (!SHEET_TABLE_STRUCTURE_UI_COMMANDS.includes(commandId) || !options.finishEdit()) return
    try {
      assertSheetTableCommandContext(raw)
      const state = options.state(), { studio, unitId, sheetId, userId } = state
      if (!studio || !unitId || !state.active || state.blocked || raw.unitId !== unitId || (raw.sheetId ?? raw.subUnitId) !== sheetId) throw new Error('表格编辑宿主已切换。')
      const version = generation, revision = studio.getWorkbookRevision(unitId), history = studio.editor.history.captureSavepoint(unitId).generation
      const selection = JSON.stringify(studio.getSelectionState(unitId, sheetId)), input = { ...raw }
      const sameHost = () => {
        const next = options.state()
        return !disposed && version === generation && next.active && !next.blocked && next.studio === studio && next.unitId === unitId && next.sheetId === sheetId
          && next.userId === userId && studio.currentUserId === userId && studio.activeWorkbookId === unitId && studio.editor.state.activeKind === 'workbook'
          && studio.getWorkbookModel(unitId)?.activeSheetId === sheetId && studio.editor.history.captureSavepoint(unitId).generation === history
      }
      const current = () => {
        if (!sameHost() || studio.getWorkbookRevision(unitId) !== revision || JSON.stringify(studio.getSelectionState(unitId, sheetId)) !== selection) throw new Error('表格、选区或内容版本已更改，请重新操作。')
      }
      const publish = (dismantle = false) => {
        current()
        try {
          const changed = studio.executeCommandSync(commandId, bindWorkbookCommandGuard({ ...input, ...(dismantle ? { dismantlePartialMerges: true } : {}) }, current))
          if (!changed || !sameHost() || studio.getWorkbookRevision(unitId) !== revision + 1) return
          pending.value = undefined
          const model = studio.getWorkbookModel(unitId), afterSelection = JSON.stringify(studio.getSelectionState(unitId, sheetId))
          const published = () => sameHost() && studio.getWorkbookRevision(unitId) === revision + 1 && studio.getWorkbookModel(unitId) === model
            && JSON.stringify(studio.getSelectionState(unitId, sheetId)) === afterSelection
          options.refresh(studio, unitId, published)
          void nextTick(() => { if (published()) options.focus() })
        } catch (failure) {
          if (!dismantle && (failure instanceof SheetTableRowMergeConfirmationError || failure instanceof SheetTableColumnMergeConfirmationError)) {
            pending.value = { count: failure.ranges.length, confirm: () => { try { publish(true) } catch (error) { pending.value = undefined; options.notify(error instanceof Error ? error.message : String(error)) } } }
            return
          }
          throw failure
        }
      }
      publish()
    } catch (failure) { options.notify(failure instanceof Error ? failure.message : String(failure)) }
  }
  return { pending, run, cancel: () => { pending.value = undefined }, confirm: () => { if (!options.state().blocked) pending.value?.confirm() } }
}
