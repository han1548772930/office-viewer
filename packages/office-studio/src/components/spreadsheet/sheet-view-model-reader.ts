import { computed, toRaw } from 'vue'
import { createBlankWorkbook, type WorkbookModel } from '../../domain/model.ts'
import { applyExcelWorkbookView, type ExcelWorkbookView } from '../../services/excelViewAdapter.ts'
import { copyWorkbookFormulaClock } from '../../features/formula/workbook-formula-clock.ts'

/** One read-only derivation per workbench content version. Callers preparing an
 * edit must clone it. The view stays authoritative; no subscriptions or second
 * history are created for its individual cell properties. */
export function createSheetViewModelReader(view: () => ExcelWorkbookView, revision: () => number, region: () => string) {
  const content = computed<WorkbookModel>(() => {
    const source = toRaw(view()), locale = region()
    void revision()
    const model = applyExcelWorkbookView(createBlankWorkbook(), source, locale)
    model.id = source.id ?? 'standalone-workbook'
    return copyWorkbookFormulaClock(source, model)
  })
  // Switching the displayed sheet is view state: retain the cell derivation and
  // update only its envelope, without subscribing to every cell again.
  const model = computed(() => {
    const value = content.value, activeSheetId = view().activeSheetId ?? value.activeSheetId
    return activeSheetId === value.activeSheetId ? value
      : copyWorkbookFormulaClock(value, { ...value, activeSheetId })
  })
  return () => model.value
}
