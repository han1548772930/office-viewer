import { MAX_ITERATION_COUNT, type IWorkbookCalculationSettings } from '../../domain/workbook-calculation.ts'

export interface FormulaCalculationOptionsDraft {
  enabled: boolean
  count: string
  change: string
}

export function formulaCalculationDraft(settings: IWorkbookCalculationSettings): FormulaCalculationOptionsDraft {
  return { enabled: settings.iterativeCalculation, count: String(settings.maxIterations), change: String(settings.maxChange) }
}

export function validateFormulaCalculationDraft(draft: FormulaCalculationOptionsDraft, previous: IWorkbookCalculationSettings):
  { settings: IWorkbookCalculationSettings; invalidCount?: never; invalidChange?: never } |
  { settings?: never; invalidCount: boolean; invalidChange: boolean } {
  if (!draft.enabled) return { settings: { ...previous, iterativeCalculation: false } }
  const maxIterations = draft.count.trim() ? Number(draft.count) : NaN
  const maxChange = draft.change.trim() ? Number(draft.change) : NaN
  const invalidCount = !Number.isInteger(maxIterations) || maxIterations < 1 || maxIterations > MAX_ITERATION_COUNT
  const invalidChange = !Number.isFinite(maxChange) || maxChange <= 0
  return invalidCount || invalidChange ? { invalidCount, invalidChange } : { settings: { iterativeCalculation: true, maxIterations, maxChange } }
}
