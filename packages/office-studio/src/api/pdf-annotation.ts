import type { FPdfPage } from './pdf-facade.ts'
import { pdfElementPageSize, projectedPdfElementBounds, type PdfPageElementPlacement, type PdfElementTransformInput, type PdfElementTransform } from './pdf-structured-content.ts'
import { pdfDefaultAnnotationAppearance, normalizeAnnotation, type PdfAnnotation, type PdfAnnotationInput,
  type PdfAnnotationColor, type PdfAnnotationQuad, type PdfPoint } from '../features/pdf/pdf-annotation-model.ts'
import { pdfDividerStrokeColor } from '../features/pdf/pdf-content-object-model.ts'

export interface PdfAnnotationStroke { color?: string | PdfAnnotationColor; width?: number; opacity?: number }
export interface PdfAnnotationStyle {
  fill?: { color: string | PdfAnnotationColor } | null
  stroke?: PdfAnnotationStroke | null
  opacity?: number | null
}
export interface PdfAnnotationMarkup {
  quadPoints?: readonly PdfAnnotationQuad[]
  color?: string | PdfAnnotationColor
  opacity?: number
  stroke?: PdfAnnotationStroke
}
export interface PdfAnnotationInk { paths: readonly (readonly PdfPoint[])[]; stroke?: PdfAnnotationStroke }
export type PdfAnnotationInsertOptions = PdfPageElementPlacement & (
  | { annotationType: 'highlight' | 'underline' | 'strikeout' | 'squiggly'; markup?: PdfAnnotationMarkup; ink?: never }
  | { annotationType: 'ink'; ink: PdfAnnotationInk; markup?: never }
)

function projectQuad(quad: PdfAnnotationQuad, project: (point: PdfPoint) => PdfPoint): PdfAnnotationQuad {
  if (!Array.isArray(quad) || quad.length !== 4) throw new RangeError('Invalid PDF annotation quad.')
  return [project(quad[0]), project(quad[1]), project(quad[2]), project(quad[3])]
}

function colorHex(color: PdfAnnotationColor): string {
  return '#' + color.map(channel => Math.round(channel * 255).toString(16).padStart(2, '0')).join('')
}

function appearance(kind: PdfAnnotation['kind'], style: PdfAnnotationStyle): Partial<PdfAnnotationInput> {
  const defaults = pdfDefaultAnnotationAppearance(kind), { fill, stroke } = style
  const patch: Partial<PdfAnnotationInput> = {}
  if (fill && kind === 'ink') throw new TypeError('PDF ink does not support fill.')
  if (fill !== undefined) patch.color = fill === null ? defaults.color : pdfDividerStrokeColor(fill.color)
  if (stroke === null) {
    patch.lineWidth = defaults.lineWidth
    if (fill === undefined) patch.color = defaults.color
  } else if (stroke) {
    if (stroke.width !== undefined) patch.lineWidth = stroke.width
    if (stroke.color !== undefined) {
      const color = pdfDividerStrokeColor(stroke.color)
      if (fill && patch.color?.some((v, i) => v !== color[i])) throw new TypeError('PDF annotation requires a single paint color.')
      patch.color = color
    }
  }
  const opacity = style.opacity === undefined ? stroke?.opacity : style.opacity
  if (opacity !== undefined) {
    if (opacity !== null && (!Number.isFinite(opacity) || opacity < 0 || opacity > 1)) throw new RangeError('Invalid PDF annotation opacity.')
    patch.opacity = opacity ?? defaults.opacity
  }
  return patch
}

/** Point-based public geometry is converted once to the displayed-page fractions used by the writer. */
export function insertPdfAnnotation(page: FPdfPage, options: PdfAnnotationInsertOptions): FPdfAnnotation {
  const kind = options.annotationType
  if (!['highlight', 'underline', 'strikeout', 'squiggly', 'ink'].includes(kind)) throw new RangeError('Unsupported PDF annotation type.')
  if (options.rotation !== undefined && options.rotation !== 0) throw new RangeError('PDF annotation rotation requires explicit point geometry.')
  const bounds = projectedPdfElementBounds(page, { ...options, width: options.width ?? 144, height: options.height ?? 36 }, 36)
  const [width, height] = pdfElementPageSize(page)
  const relative = (point: PdfPoint): PdfPoint => {
    if (!Array.isArray(point) || point.length !== 2 || !point.every(Number.isFinite)) throw new RangeError('Invalid PDF annotation point.')
    return [point[0] / width, point[1] / height]
  }
  let input: PdfAnnotationInput
  if (options.annotationType === 'ink') {
    const paths = options.ink?.paths
    if (!Array.isArray(paths) || !paths.length || paths.length > 256 || options.markup !== undefined) throw new RangeError('Invalid PDF ink paths.')
    let count = 0
    const strokes = paths.map((path: readonly PdfPoint[]) => {
      if (!Array.isArray(path) || !path.length || (count += Math.max(2, path.length)) > 16384) throw new RangeError('Invalid PDF ink path.')
      // A one-point dot needs a degenerate segment in the native path model.
      return path.length === 1 ? [relative(path[0]!), relative(path[0]!)] : path.map(relative)
    })
    input = { kind, bounds, strokes, ...appearance(kind, { stroke: options.ink.stroke }) }
  } else {
    const { quadPoints, color, opacity, stroke } = options.markup ?? {}
    if (options.ink !== undefined || quadPoints !== undefined && (!Array.isArray(quadPoints) || quadPoints.length > 1024)) {
      throw new RangeError('Invalid PDF markup quads.')
    }
    input = { kind, bounds, quads: quadPoints?.length ? quadPoints.map(quad => projectQuad(quad, relative)) : undefined,
      ...appearance(kind, { fill: color === undefined ? undefined : { color }, stroke, opacity }) }
  }
  const id = page.addAnnotation(input, { id: options.id, index: options.index })
  if (!id) throw new Error('PDF annotation insertion was not accepted.')
  return new FPdfAnnotation(page, id)
}

/** Live annotation handle. The existing getAnnotations API still returns data records. */
export class FPdfAnnotation {
  constructor(private readonly page: FPdfPage, private readonly id: string) {}
  getId(): string { return this.id }
  getType(): 'annotation' { return 'annotation' }
  getData(): Readonly<PdfAnnotation> {
    const annotation = this.page.getAnnotations().find(item => item.id === this.id)
    if (!annotation) throw new Error('PDF annotation no longer exists.')
    return annotation
  }
  isVisible(): boolean { return this.getData().visible !== false }
  isLocked(): boolean { return !!this.getData().locked }
  setVisible(visible: boolean): this {
    if (typeof visible !== 'boolean') throw new TypeError('Invalid PDF annotation visibility.')
    return this.isVisible() === visible ? this : this.change(this.getData(), { visible })
  }
  setLocked(locked: boolean): this {
    if (typeof locked !== 'boolean') throw new TypeError('Invalid PDF annotation lock.')
    return this.isLocked() === locked ? this : this.change(this.getData(), { locked })
  }
  getAnnotationType(): PdfAnnotation['kind'] { return this.getData().kind }
  getTransform(): PdfElementTransform {
    const [left, top, right, bottom] = this.getData().bounds, [w, h] = pdfElementPageSize(this.page)
    return { left: left * w, top: top * h, width: (right - left) * w, height: (bottom - top) * h, rotation: 0, flipX: false, flipY: false }
  }
  getMarkup(): Readonly<PdfAnnotationMarkup> | null {
    const item = this.getData()
    if (!item.quads.length) return null
    const [w, h] = pdfElementPageSize(this.page)
    return { color: colorHex(item.color), opacity: item.opacity, stroke: { width: item.lineWidth },
      quadPoints: item.quads.map(quad => projectQuad(quad, ([x, y]) => [x * w, y * h])) }
  }
  getInk(): Readonly<PdfAnnotationInk> | null {
    const item = this.getData()
    if (item.kind !== 'ink') return null
    const [w, h] = pdfElementPageSize(this.page)
    return { paths: item.strokes.map(path => path.map(([x, y]): PdfPoint => [x * w, y * h])),
      stroke: { color: colorHex(item.color), width: item.lineWidth, opacity: item.opacity } }
  }
  getStyle(): Readonly<PdfAnnotationStyle> {
    const item = this.getData(), color = colorHex(item.color)
    return { ...(item.kind !== 'ink' && { fill: { color } }), opacity: item.opacity,
      stroke: { width: item.lineWidth, ...(item.kind === 'ink' && { color }) } }
  }
  setStyle(style: PdfAnnotationStyle): this {
    const current = this.getData()
    return this.change(current, appearance(current.kind, style))
  }
  setPosition(left: number, top: number): this { return this.setTransform({ ...this.getTransform(), left, top }) }
  setSize(width: number, height: number): this { return this.setTransform({ ...this.getTransform(), width, height }) }
  setRotation(rotation: number): this { return this.setTransform({ ...this.getTransform(), rotation }) }
  setTransform(transform: PdfElementTransformInput): this {
    const current = this.getData(), [l, t, r, b] = current.bounds
    const { left, top, width, height, rotation, flipX = false, flipY = false } = transform
    if (![left, top, width, height, rotation].every(Number.isFinite) || rotation % 360 !== 0 || flipX !== false || flipY !== false) {
      throw new RangeError('PDF annotation rotation and reflection require explicit point geometry.')
    }
    const bounds = projectedPdfElementBounds(this.page, { left, top, width, height }, 36)
    if (bounds.every((value, index) => value === current.bounds[index])) return this
    const project = ([x, y]: PdfPoint): PdfPoint => [bounds[0] + (x - l) / (r - l) * (bounds[2] - bounds[0]),
      bounds[1] + (y - t) / (b - t) * (bounds[3] - bounds[1])]
    return this.change(current, { bounds, quads: current.quads.map(quad => projectQuad(quad, project)),
      strokes: current.strokes.map(path => path.map(project)) })
  }
  private change(current: PdfAnnotation, patch: Partial<PdfAnnotationInput>): this {
    const next = normalizeAnnotation({ ...current, ...patch })
    if (JSON.stringify(this.getData()) !== JSON.stringify(current)) throw new Error('PDF annotation changed during update.')
    if (JSON.stringify(next) !== JSON.stringify(normalizeAnnotation(current)) && !this.page.updateAnnotation(this.id, patch)) {
      throw new Error('PDF annotation update was not accepted.')
    }
    return this
  }
  bringToFront(): this { return this.move((_index, length) => length - 1) }
  sendToBack(): this { return this.move(() => 0) }
  bringForward(): this { return this.move((index, length) => Math.min(index + 1, length - 1)) }
  sendBackward(): this { return this.move(index => Math.max(index - 1, 0)) }
  private move(destination: (index: number, length: number) => number): this {
    const annotations = this.page.getAnnotations(), current = annotations.findIndex(item => item.id === this.id)
    if (current < 0) throw new Error('PDF annotation no longer exists.')
    const index = destination(current, annotations.length)
    if (current !== index && !this.page.moveAnnotation(this.id, index)) throw new Error('PDF annotation reorder was not accepted.')
    return this
  }
  remove(): void {
    this.getData()
    if (!this.page.removeAnnotation(this.id)) throw new Error('PDF annotation removal was not accepted.')
  }
}
