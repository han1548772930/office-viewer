import { PdfAnnotationType } from './pdf-kinds.ts'
import { normalizeAnnotation, validAnnotationId, visibleAnnotations, type NativePdfAnnotation, type PdfAuthoredAnnotation } from './pdf-annotation-model.ts'
import type { PdfPage } from './pdf-page-plan.ts'
import type { PdfAnnotation, PdfAnnotationBounds, PdfAnnotationFrame, PdfAnnotationInput, PdfAnnotationQuad, PdfPoint } from './pdf-annotation-model.ts'

function basis(frame: PdfAnnotationFrame, width: number, height: number) {
  const [l, t, r, b] = frame.bounds, radians = frame.angle * Math.PI / 180
  return { cx: (l + r) * width / 2, cy: (t + b) * height / 2, cos: Math.cos(radians), sin: Math.sin(radians),
    dx: (r - l) * width * (frame.flipX ? -1 : 1), dy: (b - t) * height * (frame.flipY ? -1 : 1) }
}

function pageFraction(value: number): number {
  if (!Number.isFinite(value) || value < -1e-12 || value > 1 + 1e-12) throw new RangeError('PDF annotation extends outside the page.')
  return Math.max(0, Math.min(1, value))
}

/** Undo the old placement in physical points before applying the next one, even on non-square pages. */
export function transformPdfAnnotation(item: Omit<PdfAnnotation, 'id'>, frame: PdfAnnotationFrame,
  [width, height]: readonly [number, number]): Partial<PdfAnnotationInput> {
  const original = item.frame ?? { bounds: item.bounds, angle: 0, flipX: false, flipY: false }
  const [l, t, r, b] = frame.bounds
  if (![width, height, frame.angle, l, t, r, b].every(Number.isFinite) || width <= 0 || height <= 0
    || l < 0 || t < 0 || r > 1 || b > 1 || r <= l || b <= t || typeof frame.flipX !== 'boolean' || typeof frame.flipY !== 'boolean') {
    throw new RangeError('Invalid PDF annotation placement.')
  }
  if (frame.angle === original.angle && frame.flipX === original.flipX && frame.flipY === original.flipY
    && frame.bounds.every((v, i) => Math.abs(v - original.bounds[i]!) <= Number.EPSILON)) return {}
  if (item.stampTransformable === false && (frame.angle || frame.flipX || frame.flipY)) {
    throw new RangeError('Missing or invalid PDF stamp appearance.')
  }
  if (item.kind === PdfAnnotationType.STAMP && !item.frame && !frame.angle && !frame.flipX && !frame.flipY) return { bounds: frame.bounds }
  if (item.kind === PdfAnnotationType.TEXT) {
    if (item.parentId) throw new RangeError('PDF replies have no independent placement.')
    if (item.noteTransformable === false && (frame.angle || frame.flipX || frame.flipY)) {
      throw new RangeError('Unsupported PDF note appearance.')
    }
    if (!item.frame && !frame.angle && !frame.flipX && !frame.flipY) return { bounds: frame.bounds }
  }
  const from = basis(original, width, height), to = basis(frame, width, height)
  let xMin = 1, yMin = 1, xMax = 0, yMax = 0
  function place(u: number, v: number): PdfPoint {
    const x = pageFraction((to.cx + u * to.dx * to.cos - v * to.dy * to.sin) / width)
    const y = pageFraction((to.cy + u * to.dx * to.sin + v * to.dy * to.cos) / height)
    xMin = Math.min(xMin, x); yMin = Math.min(yMin, y); xMax = Math.max(xMax, x); yMax = Math.max(yMax, y)
    return [x, y]
  }
  function project([x, y]: PdfPoint): PdfPoint {
    const dx = x * width - from.cx, dy = y * height - from.cy
    return place((from.cos * dx + from.sin * dy) / from.dx, (from.cos * dy - from.sin * dx) / from.dy)
  }
  for (const u of [-.5, .5]) for (const v of [-.5, .5]) place(u, v)
  const quads = item.quads.map(([a, b, c, d]): PdfAnnotationQuad => [project(a), project(b), project(c), project(d)])
  const strokes = item.strokes.map(path => path.map(project))
  const bounds: PdfAnnotationBounds = [xMin, yMin, xMax, yMax]
  return { frame, bounds, quads, strokes }
}

export function pdfAnnotationOutline(frame: PdfAnnotationFrame, width: number, height: number): PdfPoint[] {
  const { cx, cy, dx, dy, cos, sin } = basis(frame, width, height)
  return [[-.5, -.5], [.5, -.5], [.5, .5], [-.5, .5]].map(([x, y]) =>
    [cx + x! * dx * cos - y! * dy * sin, cy + x! * dx * sin + y! * dy * cos] as PdfPoint)
}

export interface PdfAnnotationTransformPreview {
  readonly annotationId: string
  /** Unrotated frame in displayed page fractions. Retains both reflection axes. */
  readonly bounds: PdfAnnotationBounds
  readonly angle: number
}

/** Replace in the source slot, retaining sibling order and the original native identity. */
export function withAnnotationReplacement(page: PdfPage, native: readonly NativePdfAnnotation[], updated: PdfAuthoredAnnotation): PdfPage {
  const removed = new Set(page.removedAnnotations)
  if (native.some(item => item.id === updated.id)) removed.add(updated.id)
  const annotations = [...(page.annotations ?? [])]
  const index = annotations.findIndex(item => item.id === updated.id)
  if (index < 0) annotations.push(updated)
  else annotations[index] = updated
  return { ...page, annotations: Object.freeze(annotations), removedAnnotations: Object.freeze([...removed]) }
}

export function previewAnnotationTransform(page: PdfPage, native: readonly NativePdfAnnotation[], preview: PdfAnnotationTransformPreview, backdrop = false): PdfPage {
  if (!preview || !validAnnotationId(preview.annotationId) || !Array.isArray(preview.bounds) || preview.bounds.length !== 4
    || !Number.isFinite(preview.angle)) throw new TypeError('Invalid annotation transform preview.')
  const previous = visibleAnnotations(page, native).find(item => item.id === preview.annotationId)
  if (!previous || previous.parentId || previous.visible === false || previous.locked || previous.readOnly) {
    throw new RangeError('PDF annotation is unavailable for transformation.')
  }
  const patch = transformPdfAnnotation(previous, { bounds: preview.bounds, angle: preview.angle % 360 || 0,
    flipX: previous.frame?.flipX ?? false, flipY: previous.frame?.flipY ?? false },
  page.rotation % 180 === 0 ? [page.width, page.height] : [page.height, page.width])
  if (backdrop) return withAnnotationReplacement(page, native, Object.freeze({ ...normalizeAnnotation({ ...previous, visible: false }),
    id: previous.id, rotation: page.rotation }))
  if (!patch.bounds) return page
  return withAnnotationReplacement(page, native, Object.freeze({ ...normalizeAnnotation({ ...previous, ...patch }),
    id: previous.id, rotation: page.rotation }))
}
