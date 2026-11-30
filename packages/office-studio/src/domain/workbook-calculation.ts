/** Fixed v1.6.0 workbook policy. Initialization and automatic/manual mode are separate. */
export interface IWorkbookCalculationSettings {
  iterativeCalculation: boolean
  maxIterations: number
  maxChange: number
}

export const MAX_ITERATION_COUNT = 32_767
export const DEFAULT_WORKBOOK_CALCULATION_SETTINGS: Readonly<IWorkbookCalculationSettings> = Object.freeze({
  iterativeCalculation: false, maxIterations: 100, maxChange: 0.001,
})

/** Normalize each field independently, preserving valid siblings of an invalid field. */
export function normalizeWorkbookCalculationSettings(input?: unknown): IWorkbookCalculationSettings {
  const value = input && typeof input === 'object' && !Array.isArray(input)
    ? input as Record<string, unknown> : undefined
  return {
    iterativeCalculation: typeof value?.iterativeCalculation === 'boolean' ? value.iterativeCalculation : false,
    maxIterations: typeof value?.maxIterations === 'number' && Number.isInteger(value.maxIterations)
      && value.maxIterations >= 1 && value.maxIterations <= MAX_ITERATION_COUNT ? value.maxIterations : 100,
    maxChange: typeof value?.maxChange === 'number' && Number.isFinite(value.maxChange) && value.maxChange > 0 ? value.maxChange : 0.001,
  }
}
