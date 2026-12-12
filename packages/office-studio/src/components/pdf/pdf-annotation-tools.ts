import { pdfAnnotationOutline } from '../../features/pdf/pdf-annotation-transform.ts'
import type { PdfAnnotation, PdfAnnotationBounds, PdfAnnotationColor, PdfAnnotationInput, PdfAnnotationKind, PdfAnnotationQuad, PdfPoint } from '../../features/pdf/pdf-annotation-model.ts'
import { pdfDefaultAnnotationAppearance } from '../../features/pdf/pdf-annotation-model.ts'
import type { PdfRectangle } from '../../features/pdf/pdf-link-model.ts'
import type { PdfPage } from '../../features/pdf/pdf-page-plan.ts'

export const PDF_MARKER_KINDS = ['highlight', 'underline', 'strikeout', 'squiggly'] as const
export type PdfMarkerKind = typeof PDF_MARKER_KINDS[number]
export const PDF_ANNOTATION_LABELS: Record<PdfAnnotationKind, string> = {
  highlight: '高亮', underline: '下划线', strikeout: '删除线', squiggly: '波浪线', ink: '自由绘图', text: '便签', stamp: '图章',
}
export interface PdfAnnotationStyle { paint?: PdfAnnotationInput['paint']; color: PdfAnnotationColor; opacity: number; lineWidth: number }

export function isPdfMarker(kind: PdfAnnotationKind | null): kind is PdfMarkerKind {
  return PDF_MARKER_KINDS.some(value => value === kind)
}

export function pdfAnnotationStyle(kind: PdfAnnotationKind): PdfAnnotationStyle {
  return pdfDefaultAnnotationAppearance(kind)
}

export function annotationHex([r, g, b]: PdfAnnotationColor): string {
  return '#' + [r, g, b].map(channel => Math.round(255 * channel).toString(16).padStart(2, '0')).join('')
}

export function annotationRgb(hex: string): PdfAnnotationColor | undefined {
  if (!/^#[0-9a-f]{6}$/i.test(hex)) return undefined
  return [Number.parseInt(hex.slice(1, 3), 16) / 255, Number.parseInt(hex.slice(3, 5), 16) / 255, Number.parseInt(hex.slice(5, 7), 16) / 255]
}

export function pdfMarkerAnnotation(kind: PdfMarkerKind, rectangles: readonly PdfRectangle[], rotation: PdfPage['rotation']): PdfAnnotationInput | undefined {
  if (!rectangles.length || rectangles.length > 1024) return undefined
  const quads: PdfAnnotationQuad[] = []
  let left = 1, top = 1, right = 0, bottom = 0
  for (const { x, y, width, height } of rectangles) {
    const x1 = Math.min(1, x + width), y1 = Math.min(1, y + height)
    left = Math.min(left, x); top = Math.min(top, y); right = Math.max(right, x1); bottom = Math.max(bottom, y1)
    const tl = [x, y] as const, tr = [x1, y] as const, bl = [x, y1] as const, br = [x1, y1] as const
    // Preserve the text-oriented top and baseline endpoints when the page rotates.
    quads.push(rotation === 90 ? [tr, br, tl, bl] : rotation === 180 ? [br, bl, tr, tl] : rotation === 270 ? [bl, tl, br, tr] : [tl, tr, bl, br])
  }
  return right > left && bottom > top ? { kind, bounds: [left, top, right, bottom], quads } : undefined
}

function pageDimensions(page: PdfPage): readonly [number, number] {
  return page.rotation % 180 === 0 ? [page.width, page.height] : [page.height, page.width]
}

export function pdfInkAnnotation(points: readonly PdfPoint[], style: PdfAnnotationStyle, page: PdfPage): PdfAnnotationInput | undefined {
  if (points.length < 2) return undefined
  let left = 1, top = 1, right = 0, bottom = 0
  for (const [x, y] of points) {
    left = Math.min(left, x); top = Math.min(top, y); right = Math.max(right, x); bottom = Math.max(bottom, y)
  }
  const [width, height] = pageDimensions(page), half = Math.max(.5, style.lineWidth / 2)
  const bounds: PdfAnnotationBounds = [Math.max(0, left - half / width), Math.max(0, top - half / height), Math.min(1, right + half / width), Math.min(1, bottom + half / height)]
  return bounds[0] < bounds[2] && bounds[1] < bounds[3] ? { kind: 'ink', bounds, strokes: [points], ...style } : undefined
}

export function pdfNoteBounds([x, y]: PdfPoint, page: PdfPage): PdfAnnotationBounds {
  const [width, height] = pageDimensions(page), w = Math.min(1, 24 / width), h = Math.min(1, 24 / height)
  const left = Math.max(0, Math.min(1 - w, x - w / 2)), top = Math.max(0, Math.min(1 - h, y - h / 2))
  return [left, top, left + w, top + h]
}

function pointOnStroke([x, y]: PdfPoint, a: PdfPoint, b: PdfPoint, width: number, height: number, tolerance: number): boolean {
  const dx = (b[0] - a[0]) * width, dy = (b[1] - a[1]) * height
  const px = (x - a[0]) * width, py = (y - a[1]) * height
  const length = dx * dx + dy * dy
  const t = length ? Math.max(0, Math.min(1, (px * dx + py * dy) / length)) : 0
  return Math.hypot(px - dx * t, py - dy * t) <= tolerance
}

function insideOutline(point: PdfPoint, vertices: readonly PdfPoint[]): boolean {
  const sides = vertices.map((u, i) => {
    const v = vertices[(i + 1) % vertices.length]!
    return (v[0] - u[0]) * (point[1] - u[1]) - (v[1] - u[1]) * (point[0] - u[0])
  })
  return sides.some(v => v !== 0) && (sides.every(v => v >= -1e-14) || sides.every(v => v <= 1e-14))
}

export function hitPdfAnnotation(annotations: readonly PdfAnnotation[], point: PdfPoint, page: PdfPage, width: number, height: number): PdfAnnotation | undefined {
  const [pageWidth] = pageDimensions(page)
  for (let index = annotations.length - 1; index >= 0; index--) {
    const annotation = annotations[index]!
    if (annotation.parentId || annotation.visible === false || annotation.locked || annotation.readOnly) continue
    const [left, top, right, bottom] = annotation.bounds
    const tolerance = annotation.kind === 'ink' ? Math.max(4, annotation.lineWidth * width / pageWidth / 2) : 0
    if (point[0] < left - tolerance / width || point[0] > right + tolerance / width || point[1] < top - tolerance / height || point[1] > bottom + tolerance / height) continue
    if (annotation.kind === 'ink') {
      if (annotation.strokes.some(stroke => stroke.some((b, i) => i > 0 && pointOnStroke(point, stroke[i - 1]!, b, width, height, tolerance)))) return annotation
    } else if ((annotation.kind === 'stamp' || annotation.kind === 'text') && annotation.frame) {
      const outline = pdfAnnotationOutline(annotation.frame, width, height)
      if (insideOutline([point[0] * width, point[1] * height], outline)) return annotation
    } else if (annotation.kind === 'text' || annotation.kind === 'stamp') return annotation
    // QuadPoints use Z order. Traverse the perimeter in either winding.
    else if (annotation.quads.some(([a, b, c, d]) => insideOutline(point, [a, b, d, c]))) return annotation
  }
}
