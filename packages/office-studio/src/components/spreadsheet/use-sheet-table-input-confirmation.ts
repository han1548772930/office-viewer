import { onScopeDispose, shallowRef, watch } from 'vue'
import type { OfficeStudio } from '../../api/office-studio.ts'
import { bindWorkbookCommandGuard, workbookCommandParamsSignature } from '../../api/workbook-command-guards.ts'
import { cloneModel } from '../../domain/serialization.ts'
import type { SheetCellInputCommandInput } from '../../features/sheet-workbench/sheet-cell-input-command.ts'
import { SheetTableRowMergeConfirmationError } from '../../features/sheet-tables/sheet-table-rows.ts'

interface SheetTableInputConfirmationState {
  studio?: OfficeStudio; unitId?: string; sheetId: string; userId: string
  active: boolean; blocked: boolean; draftSignature: string
  contentOwner?: object; contentVersion?: number; selectionSignature?: string
}
interface SheetTableInputConfirmationOptions {
  state(): SheetTableInputConfirmationState
  restoreFocus(): void
  notify(message: string): void
}

/** Confirmation retains the uncommitted input. It never executes a separate
 * row command: the guarded retry returns to the same atomic input handler. */
export function useSheetTableInputConfirmation(options: SheetTableInputConfirmationOptions) {
  const pending = shallowRef<{ count: number; confirm(): void }>()
  let generation = 0, disposed = false, restore: (() => void) | undefined
  watch(() => { const state = options.state(); return [state.studio, state.unitId, state.sheetId, state.userId, state.active] }, (next, before) => {
    if (before && next.some((value, index) => value !== before[index])) { generation++; pending.value = undefined; restore = undefined }
  }, { flush: 'sync' })
  onScopeDispose(() => { disposed = true; generation++; pending.value = undefined; restore = undefined })
  function captureRestore(): void {
    const state = options.state(), { studio, unitId, sheetId, userId, draftSignature, contentOwner, contentVersion, selectionSignature } = state, version = generation
    const revision = studio && unitId ? studio.getWorkbookRevision(unitId) : undefined
    const selection = studio && unitId ? workbookCommandParamsSignature(studio.getSelectionState(unitId, sheetId)) : ''
    restore = () => {
      const next = options.state()
      if (!disposed && generation === version && next.active && !next.blocked && next.studio === studio && next.unitId === unitId
        && next.sheetId === sheetId && next.userId === userId && next.draftSignature === draftSignature
        && (!studio ? next.contentOwner === contentOwner && next.contentVersion === contentVersion && next.selectionSignature === selectionSignature
          : !!unitId && studio.activeWorkbookId === unitId && studio.editor.state.activeKind === 'workbook'
          && studio.getWorkbookModel(unitId)?.activeSheetId === sheetId && studio.getWorkbookRevision(unitId) === revision
          && workbookCommandParamsSignature(studio.getSelectionState(unitId, sheetId)) === selection)) options.restoreFocus()
    }
  }
  function request(failure: unknown, input: SheetCellInputCommandInput, retry: (input: SheetCellInputCommandInput) => void): boolean {
    if (!(failure instanceof SheetTableRowMergeConfirmationError) || !input.navigation || input.dismantleMerges) return false
    const state = options.state(), { studio, unitId, sheetId, userId, draftSignature, contentOwner, contentVersion, selectionSignature } = state
    if (!state.active || state.blocked || input.unitId !== (unitId ?? 'standalone-input') || input.sheetId !== sheetId) return false
    const original = cloneModel(input), version = generation, model = studio && unitId ? studio.getWorkbookModel(unitId) : undefined
    const revision = studio && unitId ? studio.getWorkbookRevision(unitId) : undefined, history = studio && unitId ? studio.editor.history.captureSavepoint(unitId).generation : undefined
    const selection = studio && unitId ? workbookCommandParamsSignature(studio.getSelectionState(unitId, sheetId)) : '', signature = workbookCommandParamsSignature(original)
    const current = () => {
      const next = options.state()
      if (disposed || version !== generation || !next.active || next.blocked || next.studio !== studio || next.unitId !== unitId
        || next.sheetId !== sheetId || next.userId !== userId || next.draftSignature !== draftSignature || workbookCommandParamsSignature(original) !== signature
        || (studio ? !unitId || studio.currentUserId !== userId || studio.activeWorkbookId !== unitId || studio.editor.state.activeKind !== 'workbook'
          || studio.getWorkbookModel(unitId) !== model || model?.activeSheetId !== sheetId || studio.getWorkbookRevision(unitId) !== revision
          || studio.editor.history.captureSavepoint(unitId).generation !== history || workbookCommandParamsSignature(studio.getSelectionState(unitId, sheetId)) !== selection
          : next.contentOwner !== contentOwner || next.contentVersion !== contentVersion || next.selectionSignature !== selectionSignature)) throw new Error('输入草稿、表格、选区或内容版本已更改，请重新提交。')
    }
    pending.value = { count: failure.ranges.length, confirm() {
      try { current(); retry(bindWorkbookCommandGuard({ ...cloneModel(original), dismantleMerges: true }, current)) }
      catch (error) { options.notify(error instanceof Error ? error.message : String(error)) }
      finally { pending.value = undefined; captureRestore() }
    } }
    return true
  }
  return { pending, request, confirm: () => { if (!options.state().blocked) pending.value?.confirm() },
    cancel: () => { if (!options.state().blocked) { pending.value = undefined; captureRestore() } },
    closed: () => { const callback = restore; restore = undefined; callback?.() } }
}
