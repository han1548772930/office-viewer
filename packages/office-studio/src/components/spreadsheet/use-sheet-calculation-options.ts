import { computed, ref, shallowRef, watch } from 'vue'
import type { OfficeStudio } from '../../api/office-studio.ts'
import { SHEET_CALCULATION_OPTIONS_OPERATION } from '../../api/sheet-function-commands.ts'
import { bindWorkbookCommandGuard } from '../../api/workbook-command-guards.ts'
import { normalizeWorkbookCalculationSettings, type IWorkbookCalculationSettings } from '../../domain/workbook-calculation.ts'
import { canEditWorksheetProtection } from '../../features/sheet-protection/range-protection.ts'
import { equivalentModelData } from '../../platform/commands/model-equivalence.ts'
import { toExcelWorkbookView, type ExcelWorkbookView } from '../../services/excelViewAdapter.ts'

interface CalculationOptionsWorkbench {
  studio(): OfficeStudio | undefined
  workbook(): ExcelWorkbookView
  viewGeneration(): number
  active(): boolean
  userId(): string
  finishEdit(): boolean
  changed(view: ExcelWorkbookView, published: boolean): void
  focus(): void
}

interface CalculationOptionsOwner {
  studio: OfficeStudio | undefined
  unitId: string | undefined
  userId: string
}

interface CalculationOptionsRequest extends CalculationOptionsOwner {
  revision: number
  historyGeneration?: number
  settings: IWorkbookCalculationSettings
}

export function useSheetCalculationOptions(workbench: CalculationOptionsWorkbench) {
  const request = shallowRef<CalculationOptionsRequest>()
  const error = ref('')
  let focusOwner: CalculationOptionsOwner | undefined
  const context = (): CalculationOptionsOwner => ({ studio: workbench.studio(), unitId: workbench.workbook().id, userId: workbench.userId() })
  const active = ({ studio, unitId, userId }: CalculationOptionsOwner): boolean => workbench.active() && studio === workbench.studio()
    && unitId === workbench.workbook().id && userId === workbench.userId()
    && (!studio || !studio.isDisposed && studio.activeWorkbookId === unitId && studio.editor.state.activeKind === 'workbook')
  const canEditWorkbook = (target: CalculationOptionsOwner): boolean => active(target) && !target.studio?.isReadOnly
    && workbench.workbook().sheets.every(sheet => canEditWorksheetProtection(sheet, target.userId))
  const ribbonAvailable = computed(() => {
    const target = context(), { studio, unitId } = target
    return canEditWorkbook(target) && (!studio || !studio.getCommandDisabledReasons(SHEET_CALCULATION_OPTIONS_OPERATION, unitId).length)
  })
  const editable = computed(() => {
    const target = request.value
    return !!target && canEditWorkbook(target)
  })
  const settings = computed(() => request.value?.settings)

  function close(restoreFocus = true): void {
    if (request.value) focusOwner = restoreFocus ? request.value : undefined
    request.value = undefined
    error.value = ''
  }

  function afterClose(): void {
    const owner = focusOwner
    focusOwner = undefined
    if (owner && !request.value && active(owner)) workbench.focus()
  }

  function open(): boolean {
    const owner = context()
    if (!active(owner) || !workbench.finishEdit() || !active(owner)) return false
    const { studio, unitId } = owner
    const model = studio && unitId ? studio.getWorkbookModel(unitId) : workbench.workbook()
    if (!model) return false
    focusOwner = undefined
    error.value = ''
    request.value = { ...owner,
      revision: studio && unitId ? studio.getWorkbookRevision(unitId) : workbench.viewGeneration(),
      historyGeneration: studio && unitId ? studio.editor.history.captureSavepoint(unitId).generation : undefined,
      settings: normalizeWorkbookCalculationSettings(model.calculationSettings),
    }
    return true
  }

  function executeOpen(): boolean {
    if (!ribbonAvailable.value) return false
    const { studio, unitId } = context()
    return studio && unitId ? studio.executeCommandSync(SHEET_CALCULATION_OPTIONS_OPERATION, { unitId }) : open()
  }

  function confirm(next: IWorkbookCalculationSettings): void {
    const target = request.value
    if (!target || !editable.value) return
    error.value = ''
    const { studio, unitId, revision } = target
    try {
      if (studio && unitId) {
        const assertCurrent = (): void => {
          if (request.value !== target || !editable.value || studio.getWorkbookRevision(unitId) !== revision
            || studio.editor.history.captureSavepoint(unitId).generation !== target.historyGeneration) {
            throw new Error('工作簿已更改，请重新打开计算选项。')
          }
        }
        const input = bindWorkbookCommandGuard({ unitId, settings: next }, assertCurrent)
        if (!studio.executeCommandSync('sheet.command.set-workbook-calculation-settings', input)) {
          throw new Error('无法更新当前工作簿的计算选项。')
        }
        const model = studio.getWorkbookModel(unitId)
        if (request.value === target && active(target) && model && studio.getWorkbookRevision(unitId) !== revision) {
          workbench.changed(toExcelWorkbookView(model), true)
        }
      } else {
        if (workbench.viewGeneration() !== revision) throw new Error('工作簿已更改，请重新打开计算选项。')
        if (!equivalentModelData(target.settings, next)) workbench.changed({ ...workbench.workbook(), calculationSettings: next }, false)
      }
      if (request.value === target) close()
    } catch (failure) {
      if (request.value === target) error.value = failure instanceof Error ? failure.message : '无法更新当前工作簿的计算选项。'
    }
  }

  watch([workbench.studio, () => workbench.workbook().id, workbench.active, workbench.userId], () => close(false), { flush: 'sync' })
  return { settings, error, editable, ribbonAvailable, open, executeOpen, confirm, close, afterClose }
}
