import { DocWrapStyle } from '../../../domain/document-kinds'
import { drawingAffinePoint, invertDrawingAffine } from '../../../domain/drawing-affine'
import type { DocumentLayoutChart } from '../layout/document-chart-layout'
import type { DocumentShapeRasterSources } from '../shapes/document-shape-raster'
import type { DocumentChartRenderSources } from '../charts/document-chart-render-owner'
import { documentShapeAtPoint } from './document-shape-canvas'

/** Foreground content can obscure a note before its story becomes active.
 * Use physical instances and the same prepared sources as the Canvas scene. */
export function documentDrawingCoversNote(page: number, x: number, y: number,
  shapes: DocumentShapeRasterSources, charts: readonly DocumentLayoutChart[], rendered: DocumentChartRenderSources,
  visible: (key: string) => boolean): boolean {
  for (const [key, entry] of shapes) {
    const { shape, raster } = entry
    if (shape.page !== page || shape.shape.placement.wrappingStyle !== DocWrapStyle.InFrontOfText || raster.command.kind !== 'image'
      || !visible('shape:' + shape.shape.id) || x < shape.x || x > shape.x + shape.width || y < shape.y || y > shape.y + shape.height) continue
    if (documentShapeAtPoint(new Map([[key, entry]]), x, y, shape.host, false, true)) return true
  }
  for (const { chart, page: owner, geometry, clip } of charts) {
    if (owner !== page || chart.placement.wrappingStyle !== DocWrapStyle.InFrontOfText
      || !rendered.get(chart.id)?.length || !visible('chart:' + chart.id)
      || clip && (x < clip.x || x >= clip.x + clip.width || y < clip.y || y >= clip.y + clip.height)) continue
    const point = drawingAffinePoint(invertDrawingAffine(geometry.matrix), x, y)
    if (point.x >= 0 && point.x < geometry.width && point.y >= 0 && point.y < geometry.height) return true
  }
  return false
}
