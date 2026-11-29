import type { DocumentDrawingShapeDTO, DocumentDrawingState } from '../domain/document-shapes.ts'
import type { DocumentDrawingChartDTO } from '../domain/document-charts.ts'
import { normalizeDocumentShapes } from '../features/document/shapes/document-shape-model.ts'
import { normalizeDocumentCharts } from '../features/document/charts/document-chart-model.ts'
import { normalizeDocumentDrawingState } from '../features/document/shapes/document-drawing-state.ts'

export interface DocumentShapeFields { shapes?: DocumentDrawingShapeDTO[]; charts?: DocumentDrawingChartDTO[]; drawingState?: DocumentDrawingState }
/** Inspect property descriptors before normalization or JSON cloning can read
 * accessors or erase invalid shape/graph data. */
export function documentShapeFieldsFromInput(source: unknown): DocumentShapeFields {
  if (!source || typeof source !== 'object' || Array.isArray(source)) throw new TypeError('文档形状宿主必须为普通数据。')
  const fields = Object.getOwnPropertyDescriptors(source), result: DocumentShapeFields = {}
  for (const key of ['shapes', 'charts', 'drawingState'] as const) {
    const field = fields[key]
    if (!field) continue
    if (!field.enumerable || !('value' in field)) throw new TypeError('文档形状宿主不能包含访问器或隐藏字段。')
    if (field.value === undefined) continue
    if (key === 'shapes') result.shapes = normalizeDocumentShapes(field.value)
    else if (key === 'charts') result.charts = normalizeDocumentCharts(field.value)
    else result.drawingState = normalizeDocumentDrawingState(field.value)
  }
  return result
}
