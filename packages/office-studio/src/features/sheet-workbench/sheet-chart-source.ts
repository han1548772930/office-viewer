import type { ChartModel } from '../../domain/model.ts'

/** Both linked reports and chart-only reports own the source. Mapping and presentation remain editable. */
export function sheetChartSourceLocked(chart: Pick<ChartModel, 'pivotTableId' | 'ownedPivot'> | null | undefined): boolean {
  return Boolean(chart?.pivotTableId || chart?.ownedPivot)
}
