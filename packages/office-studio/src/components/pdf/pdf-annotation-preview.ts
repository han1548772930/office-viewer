import type { PdfPoint } from '../../features/pdf/pdf-annotation-model.ts'
import type { PdfRectangle } from '../../features/pdf/pdf-link-model.ts'
import type { PdfPage } from '../../features/pdf/pdf-page-plan.ts'
import type { DrawCommand, LineCommand } from '../../rendering/contracts.ts'
import { interactionTint } from '../../rendering/interaction-colors.ts'
import { annotationHex, pdfMarkerAnnotation, type PdfAnnotationStyle, type PdfMarkerKind } from './pdf-annotation-tools.ts'

/** Share path-length phase across sampled pen segments, resetting only for a new stroke or text run. */
function appendStroke(commands: DrawCommand[], points: readonly PdfPoint[], style: PdfAnnotationStyle,
  width: number, height: number, scale: number): void {
  const { paint } = style, pen = paint?.style
  const color = interactionTint(annotationHex(paint?.color ?? style.color), paint && !paint.inheritOpacity ? paint.style.opacity : style.opacity)
  const dash = pen?.dash.map(value => value * scale)
  const line: Omit<LineCommand, 'x1' | 'x2' | 'y1' | 'y2'> = { kind: 'line', color,
    width: Math.max(.5, style.lineWidth * scale), lineCap: pen?.lineCap ?? 'round', clip: { x: 0, y: 0, width, height } }
  let offset = (pen?.dashPhase ?? 0) * scale
  for (let i = 1; i < points.length; i++) {
    const [x1, y1] = points[i - 1]!, [x2, y2] = points[i]!
    if (x1 === x2 && y1 === y2) continue
    commands.push({ ...line, x1, y1, x2, y2, ...(dash?.length ? { dash, dashOffset: offset } : {}) })
    if (dash?.length) offset += Math.hypot(x2 - x1, y2 - y1)
  }
}

export function appendPdfInkPreview(commands: DrawCommand[], points: readonly PdfPoint[], style: PdfAnnotationStyle,
  page: PdfPage, width: number, height: number): void {
  const scale = width / (page.rotation % 180 === 0 ? page.width : page.height)
  appendStroke(commands, points.map(([x, y]) => [x * width, y * height]), style, width, height, scale)
}

/** Baselines follow the text's own bottom edge, including text on quarter-turned pages. */
export function appendPdfMarkerPreview(commands: DrawCommand[], kind: PdfMarkerKind, rectangles: readonly PdfRectangle[],
  style: PdfAnnotationStyle, page: PdfPage, width: number, height: number, cssWidth: number): void {
  const quads = pdfMarkerAnnotation(kind, rectangles, page.rotation)?.quads
  if (!quads) return
  const scale = width / (page.rotation % 180 === 0 ? page.width : page.height)
  const pixel = ([x, y]: PdfPoint): PdfPoint => [x * width, y * height]
  const mid = (a: PdfPoint, b: PdfPoint): PdfPoint => [(a[0] + b[0]) / 2, (a[1] + b[1]) / 2]
  for (const [tl, tr, bl, br] of quads) {
    if (kind === 'highlight') {
      const corners = [tl, tr, br, bl].map(pixel)
      commands.push({ kind: 'polygon', points: corners.map(([x, y]) => ({ x, y })),
        fill: interactionTint(annotationHex(style.color), style.opacity), clip: { x: 0, y: 0, width, height } })
      if (style.paint) appendStroke(commands, [...corners, corners[0]!], style, width, height, scale)
      continue
    }
    const start = pixel(kind === 'strikeout' ? mid(tl, bl) : bl), end = pixel(kind === 'strikeout' ? mid(tr, br) : br)
    if (kind !== 'squiggly') {
      appendStroke(commands, [start, end], style, width, height, scale)
      continue
    }
    const dx = end[0] - start[0], dy = end[1] - start[1], length = Math.hypot(dx, dy)
    if (!length) continue
    const path: PdfPoint[] = [start], amplitude = 2 * width / cssWidth
    for (let step = 1; step <= 8; step++) {
      const displacement = (step % 2 ? amplitude : -amplitude) / length
      path.push([start[0] + dx * step / 8 - dy * displacement, start[1] + dy * step / 8 + dx * displacement])
    }
    appendStroke(commands, path, style, width, height, scale)
  }
}
