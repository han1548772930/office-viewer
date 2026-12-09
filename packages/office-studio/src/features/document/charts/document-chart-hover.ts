import type { DocumentModel } from '../../../domain/model'
import { drawingAffinePoint, invertDrawingAffine } from '../../../domain/drawing-affine'
import type { ChartVector } from '../../charts/chart-geometry'
import type { DocumentCanvasDrawing } from '../controllers/document-drawing-canvas'
import { documentDrawingAtPoint } from '../controllers/document-drawing-canvas'
import type { DocumentLayoutChart } from '../layout/document-chart-layout'
import { drawingDescendants, drawingRefKey, indexDrawingState, readDrawingState } from '../../drawing-groups/drawing-group-model'
import { sameDocumentBlockHost } from '../model/document-block-host'

/** Selection still belongs to a group; content hover addresses only the
 * actually painted leaf of this physical page/story instance. */
export function documentChartHoverPlacement(model: DocumentModel, objects: readonly DocumentCanvasDrawing[], charts: readonly DocumentLayoutChart[],
  top: DocumentCanvasDrawing | undefined, point: ChartVector): { placement: DocumentLayoutChart; point: ChartVector } | undefined {
  if (!top) return
  if (top.ref.kind === 'group') {
    const refs = new Set(drawingDescendants(indexDrawingState(readDrawingState(model.drawingState)), [top.ref]).map(drawingRefKey))
    top = documentDrawingAtPoint(objects.filter(object => object.ref.kind !== 'group' && object.page === top!.page && sameDocumentBlockHost(object.host, top!.host)
      && refs.has(drawingRefKey(object.ref))).map(object => ({ ...object, groupId: undefined, selectable: true })), point.x, point.y, true)
  }
  if (!top || top.ref.kind !== 'chart') return
  const placement = charts.find(chart => top!.key ? chart.key === top!.key : chart.chart.id === top!.ref.id && chart.page === top!.page && sameDocumentBlockHost(chart.host, top!.host))
  if (!placement || placement.clip && !inside(placement.clip, point)) return
  let local: ChartVector
  try { local = drawingAffinePoint(invertDrawingAffine(placement.geometry.matrix), point.x, point.y) } catch { return }
  if (!inside({ x: 0, y: 0, width: placement.geometry.width, height: placement.geometry.height }, local)) return
  return { placement, point: local }
}
function inside(rect: { x: number; y: number; width: number; height: number }, point: ChartVector): boolean {
  return Number.isFinite(point.x) && Number.isFinite(point.y) && point.x >= rect.x && point.y >= rect.y && point.x <= rect.x + rect.width && point.y <= rect.y + rect.height
}
