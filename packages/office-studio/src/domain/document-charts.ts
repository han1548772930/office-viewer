import type { CellScalar, ChartModel } from './model'
import type { DrawingAffineGeometry } from './drawing-affine'
import type { DocumentShapePlacement } from './document-shapes'

export interface DocumentChartDataCell {
  numberFormat?: string
  formula?: string
  cachedDataType?: string
}

/** An independently editable chart data source belongs to its document. */
export interface DocumentChartData {
  fields: string[]
  records: CellScalar[][]
  formattedRecords?: Array<Array<string | null>>
  /** Sparse authoring data in worksheet coordinates, with the field names at row 0. */
  cells?: Record<string, DocumentChartDataCell>
  date1904?: boolean
}
export type DocumentChartPresentation = Pick<ChartModel, 'type' | 'title' | 'subtitle' | 'theme' | 'palette' | 'options' | 'legend' | 'categoryField' | 'valueFields' | 'seriesToCategory' | 'xAxis' | 'yAxis' | 'revision'>
export interface DocumentDrawingChartDTO extends DocumentChartPresentation {
  id: string
  data: DocumentChartData
  geometry: DrawingAffineGeometry
  placement: DocumentShapePlacement
  name?: string
  description?: string
  visible?: boolean
  selectable?: boolean
  metadata?: Record<string, unknown>
}
export interface DocumentChartAtom { version: 1; chartId: string; runId: string }
