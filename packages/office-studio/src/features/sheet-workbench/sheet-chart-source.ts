import type { ChartModel } from '../../domain/model.ts'

/** Both linked reports and chart-only reports own the source. Mapping and presentation remain editable. */
export function sheetChartSourceLocked(chart: Pick<ChartModel, 'pivotTableId' | 'ownedPivot'> | null | undefined): boolean {
  return Boolean(chart?.pivotTableId || chart?.ownedPivot)
}

/** Initial width from the Sheets chart controller, limits from the desktop sidebar. */
export function sheetChartPanelWidth(size = 340): number {
  return Number.isFinite(size) ? Math.min(800, Math.max(280, size)) : 340
}
