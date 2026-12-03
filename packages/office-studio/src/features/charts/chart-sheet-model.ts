import type { ChartModel, SpreadsheetSheet, WorkbookModel } from '../../domain/model.ts'

export const CHART_SHEET_METADATA_KEY = 'officeChartSheet'
export const SHEET_TYPES = { GRID: 0, KANBAN: 1, GANTT: 2, CHART: 3 } as const

/** The primary chart owns the page; its author geometry is independent of viewport fitting. */
export interface ChartSheetDescriptor {
  version: 1
  primaryChartId: string
  zoomToFit?: boolean
}

export function readChartSheet(sheet: Pick<SpreadsheetSheet, 'metadata'>): ChartSheetDescriptor | undefined {
  const value = sheet.metadata?.[CHART_SHEET_METADATA_KEY]
  if (value === undefined) return undefined
  if (!value || typeof value !== 'object' || Array.isArray(value) || !('version' in value) || value.version !== 1
    || !('primaryChartId' in value) || typeof value.primaryChartId !== 'string' || !value.primaryChartId.trim()
    || 'zoomToFit' in value && value.zoomToFit !== undefined && typeof value.zoomToFit !== 'boolean') {
    throw new TypeError('图表工作表主图描述无效。')
  }
  return { version: 1, primaryChartId: value.primaryChartId,
    ...('zoomToFit' in value && typeof value.zoomToFit === 'boolean' ? { zoomToFit: value.zoomToFit } : {}) }
}

export function primaryChartForSheet(workbook: WorkbookModel, sheetId: string): ChartModel | undefined {
  const sheet = workbook.sheets.find(item => item.id === sheetId), descriptor = sheet && readChartSheet(sheet)
  return descriptor ? workbook.charts?.find(chart => chart.sheetId === sheetId && chart.id === descriptor.primaryChartId) : undefined
}
