import { DocDrawingKind } from '../../../domain/document-kinds'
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
  if (top.ref.kind === DocDrawingKind.Group) {
    const refs = new Set(drawingDescendants(indexDrawingState(readDrawingState(model.drawingState)), [top.ref]).map(drawingRefKey))
    top = documentDrawingAtPoint(objects.filter(object => object.ref.kind !== DocDrawingKind.Group && object.page === top!.page && sameDocumentBlockHost(object.host, top!.host)
      && (!top!.key || object.groupInstanceKey === top!.key) && refs.has(drawingRefKey(object.ref))).map(object => ({ ...object, groupId: undefined, selectable: true })), point.x, point.y, true)
  }
  if (!top || top.ref.kind !== DocDrawingKind.Chart) return
  const hit = top
  const candidates = charts.filter(chart => chart.chart.id === hit.ref.id && chart.page === hit.page
    && sameDocumentBlockHost(chart.host, hit.host) && (!hit.key || chart.key === hit.key))
  const placement = candidates.length === 1 ? candidates[0] : undefined
  if (!placement || placement.clip && !inside(placement.clip, point)) return
  let local: ChartVector
  try { local = drawingAffinePoint(invertDrawingAffine(placement.geometry.matrix), point.x, point.y) } catch { return }
  if (!inside({ x: 0, y: 0, width: placement.geometry.width, height: placement.geometry.height }, local)) return
  return { placement, point: local }
}
function inside(rect: { x: number; y: number; width: number; height: number }, point: ChartVector): boolean {
  return Number.isFinite(point.x) && Number.isFinite(point.y) && point.x >= rect.x && point.y >= rect.y && point.x <= rect.x + rect.width && point.y <= rect.y + rect.height
}
