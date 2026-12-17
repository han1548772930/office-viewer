import { PdfObjectKind } from '../features/pdf/pdf-kinds.ts'
import { FPdfTransformable } from './pdf-structured-content.ts'
import type { FPdfPage } from './pdf-facade.ts'
import type { PdfAnnotationBounds } from '../features/pdf/pdf-annotation-model.ts'
import { pdfDefaultElementInsertionPlacement } from '../features/pdf/pdf-content-placement.ts'
import { normalizeContentObject, normalizePdfDividerStyle, pdfDividerStrokeColor, type PdfContentObject, type PdfContentObjectInput, type PdfDividerStrokeStyle } from '../features/pdf/pdf-content-object-model.ts'

/** Top-left position, frame size, and initial stroke in PDF points. */
export interface PdfDividerInsertOptions {
  readonly id?: string
  readonly index?: number
  readonly left?: number
  readonly top?: number
  readonly width?: number
  readonly height?: number
  readonly rotation?: number
  readonly strokeWidth?: number
  readonly strokeColor?: string | readonly number[]
}

/** Replacement stroke in PDF points. Omitted fields take their default values. */
export interface PdfDividerStroke extends Partial<PdfDividerStrokeStyle> {
  readonly width?: number
  readonly color?: string | readonly number[]
  /** False removes the painted stroke while retaining the editable divider. */
  readonly enabled?: boolean
}

export interface PdfDividerTransform {
  readonly left: number
  readonly top: number
  readonly width: number
  readonly height: number
  readonly rotation: number
  readonly flipX: boolean
  readonly flipY?: boolean
}

type DividerPage = Pick<FPdfPage, 'getGeometry' | 'getContentObjects' | 'addContentObject' | 'updateContentObject' | 'moveContentObject' | 'removeContentObject'>

function displayedSize(page: DividerPage): readonly [number, number] {
  const { width, height, rotation } = page.getGeometry()
  return rotation % 180 === 0 ? [width, height] : [height, width]
}

function boundsInPage(page: DividerPage, { left, top, width, height }: Omit<PdfDividerTransform, 'rotation' | 'flipX'>): PdfAnnotationBounds {
  if (![left, top, width, height].every(Number.isFinite) || width <= 0 || height <= 0) throw new RangeError('Invalid PDF divider placement.')
  const [pageWidth, pageHeight] = displayedSize(page)
  return [left / pageWidth, top / pageHeight, (left + width) / pageWidth, (top + height) / pageHeight]
}

/** A live handle to one editable PDF vector divider. */
export class FPdfDivider extends FPdfTransformable<DividerPage> {
  protected currentObject() { return this.getData() }
  getType(): 'path' { return 'path' }

  getData(): Readonly<PdfContentObject> {
    const object = this.page.getContentObjects().find(object => object.id === this.id && object.kind === PdfObjectKind.DIVIDER)
    if (!object) throw new Error('PDF divider no longer exists.')
    return Object.freeze({ ...normalizeContentObject(object), id: object.id, basisRotation: object.basisRotation })
  }

  getStroke(): Readonly<PdfDividerStroke> {
    const data = this.getData()
    return Object.freeze({ ...data.dividerStyle, color: data.stroke ?? pdfDividerStrokeColor(), width: data.lineWidth,
      ...(data.stroke === null ? { enabled: false } : {}) })
  }

  setStroke(stroke: PdfDividerStroke): this {
    if (!stroke || typeof stroke !== 'object' || Array.isArray(stroke) || Object.keys(stroke).some(key =>
      !['color', 'width', 'enabled', 'dash', 'dashPhase', 'opacity', 'lineCap', 'lineJoin', 'miterLimit'].includes(key))) {
      throw new TypeError('Invalid PDF divider stroke.')
    }
    const { color, width = 1, enabled = true, ...style } = stroke
    if (typeof enabled !== 'boolean') throw new TypeError('Invalid PDF divider stroke visibility.')
    const normalizedColor = pdfDividerStrokeColor(color)
    return this.update({ stroke: enabled ? normalizedColor : null, lineWidth: width, dividerStyle: normalizePdfDividerStyle(style) })
  }

  remove(): void {
    this.getData()
    if (!this.page.removeContentObject(this.id)) throw new Error('PDF divider removal was not accepted.')
  }

  private update(patch: Partial<PdfContentObjectInput>): this {
    const current = this.getData()
    const before = normalizeContentObject(current), after = normalizeContentObject({ ...current, ...patch })
    if (JSON.stringify(before) !== JSON.stringify(after) && !this.page.updateContentObject(this.id, patch)) {
      throw new Error('PDF divider update was not accepted.')
    }
    return this
  }


}

// The PDF Facade documents explicit geometry, stroke and z-order for dividers.
// https://docs.univer.ai/reference/facade/pdf-page#insertdivider
export function insertPdfDivider(page: DividerPage, options: PdfDividerInsertOptions = {}): FPdfDivider {
  if (!options || typeof options !== 'object' || Array.isArray(options)) throw new TypeError('Invalid PDF divider insertion options.')
  const defaults = pdfDefaultElementInsertionPlacement(page.getGeometry(), { kind: 'divider' })
  const { left = defaults.left, top = defaults.top, width = defaults.width, height = defaults.height,
    rotation = 0, strokeWidth = 1, strokeColor, id, index } = options
  const objectId = page.addContentObject({ kind: 'divider', bounds: boundsInPage(page, { left, top, width, height }), angle: rotation,
    lineWidth: strokeWidth, stroke: pdfDividerStrokeColor(strokeColor) }, { id, index })
  if (!objectId) throw new Error('PDF divider insertion was not accepted.')
  return new FPdfDivider(page, objectId)
}

export function getPdfDividers(page: DividerPage): readonly FPdfDivider[] {
  return page.getContentObjects().filter(object => object.kind === PdfObjectKind.DIVIDER).map(object => new FPdfDivider(page, object.id))
}
