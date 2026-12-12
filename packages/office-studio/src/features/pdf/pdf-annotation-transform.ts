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
  if (item.kind === 'stamp' || item.kind === 'text') {
    if (frame.angle || frame.flipX || frame.flipY) throw new RangeError('This PDF annotation has no editable point geometry.')
    return { bounds: frame.bounds }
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
