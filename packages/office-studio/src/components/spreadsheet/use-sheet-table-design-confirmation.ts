import { onBeforeUnmount, shallowRef } from 'vue'
import type { OfficeStudio } from '../../api/office-studio.ts'
import { bindWorkbookCommandGuard, workbookCommandParamsSignature } from '../../api/workbook-command-guards.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { SHEET_TABLE_DESIGN_COMMAND, type SheetTableDesignInput } from '../../features/sheet-tables/sheet-table-design.ts'
import { SheetTableRowMergeConfirmationError } from '../../features/sheet-tables/sheet-table-rows.ts'

/** Only confirmation state belongs to the component; the command owns geometry/history. */
export function useSheetTableDesignConfirmation(onError: (message: string) => void) {
  const pending = shallowRef<{ studio: OfficeStudio; input: SheetTableDesignInput; signature: string; ranges: SheetTableRowMergeConfirmationError['ranges'];
    current(): void; complete(changed: boolean): void }>()
  let stopped = false
  onBeforeUnmount(() => { stopped = true; pending.value = undefined })
  function execute(studio: OfficeStudio, input: SheetTableDesignInput, current: () => void, complete: (changed: boolean) => void): void {
    if (stopped) return
    try {
      current()
      const changed = studio.executeCommandSync<SheetTableDesignInput, boolean>(SHEET_TABLE_DESIGN_COMMAND, bindWorkbookCommandGuard(input, current))
      complete(changed)
    } catch (failure) {
      if (failure instanceof SheetTableRowMergeConfirmationError && !input.dismantlePartialMerges) {
        const snapshot = cloneModel(input)
        pending.value = { studio, input: snapshot, signature: workbookCommandParamsSignature(snapshot), ranges: cloneModel(failure.ranges), current, complete }
      } else onError(failure instanceof Error ? failure.message : String(failure))
    }
  }
  function confirm(): void {
    const captured = pending.value
    if (!captured || stopped) return
    pending.value = undefined
    try {
      captured.current()
      if (workbookCommandParamsSignature(captured.input) !== captured.signature) throw new Error('表格设计确认参数已改变，请重新应用设置。')
      execute(captured.studio, { ...cloneModel(captured.input), dismantlePartialMerges: true }, captured.current, captured.complete)
    } catch (failure) { onError(failure instanceof Error ? failure.message : String(failure)) }
  }
  return { pending, execute, confirm, cancel: () => { pending.value = undefined } }
}
