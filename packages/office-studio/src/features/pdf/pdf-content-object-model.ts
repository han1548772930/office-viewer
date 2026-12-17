import { PdfObjectKind } from './pdf-kinds.ts'
import type { PdfAnnotationBounds, PdfAnnotationColor, PdfPoint } from './pdf-annotation-model.ts'
import { isPdfImageSourceType, type PdfImageSourceType } from './pdf-image-source.ts'
import type { PdfPage } from './pdf-page-plan.ts'
import { normalizePdfStructuredContent, pdfStructuredBytes, pdfStructuredKind, type PdfStructuredContent, type PdfTextBaseline } from './pdf-structured-content.ts'
import { normalizePdfWordArt, type PdfWordArtStyle } from './pdf-word-art.ts'
import { pdfTextBoxText } from './pdf-text-box-content.ts'

export type PdfContentObjectKind = typeof PdfObjectKind[keyof typeof PdfObjectKind]
const objectKinds = Object.values(PdfObjectKind)
export type PdfContentAlignment = 'left' | 'center' | 'right' | 'justify'
export type PdfContentDirection = 'ltr' | 'rtl' | 'vertical'
export const PDF_CONTENT_IMAGE_FORMATS = ['avif', 'bmp', 'gif', 'jpeg', 'png', 'webp'] as const
export type PdfContentImageFormat = typeof PDF_CONTENT_IMAGE_FORMATS[number]

export function isPdfContentImageFormat(value: unknown): value is PdfContentImageFormat {
  return PDF_CONTENT_IMAGE_FORMATS.some(format => format === value)
}
export type PdfTextAutoFit = 'none' | 'shrinkText' | 'resizeShape'
export type PdfVisualSignatureMethod = 'drawn' | 'typed' | 'image'

export interface PdfContentObjectInsertion {
  readonly id?: string
  readonly index?: number
}

export interface PdfDividerStrokeStyle {
  readonly opacity: number
  readonly dash: readonly number[]
  readonly dashPhase: number
  readonly lineCap: 'butt' | 'round' | 'square'
  readonly lineJoin: 'miter' | 'round' | 'bevel'
  readonly miterLimit: number
}

const DEFAULT_DIVIDER_COLOR: PdfAnnotationColor = Object.freeze([205 / 255, 208 / 255, 216 / 255])

export interface PdfContentImage {
  readonly assetId: string
  readonly imageSourceType?: PdfImageSourceType
  readonly crop: PdfAnnotationBounds
  readonly width: number
  readonly height: number
  readonly opacity?: number
  readonly visualSignature?: PdfVisualSignatureMethod
}

export interface PdfContentImageAsset {
  readonly id: string
  readonly format: PdfContentImageFormat
  readonly blob: Blob
}

/** Dimensionless source advances keyed by Unicode scalar, in ascending order. */
interface PdfNativeTextMetrics {
  readonly fontName: string
  readonly bold: boolean
  readonly italic: boolean
  readonly ascent: number
  readonly descent: number
  readonly widths: readonly (readonly [number, number])[]
}

function normalizeNativeMetrics(metrics: PdfNativeTextMetrics, kind: PdfContentObjectKind): PdfNativeTextMetrics {
  const { fontName, bold, italic, ascent, descent, widths } = metrics
  if (kind !== PdfObjectKind.TEXT || typeof fontName !== 'string' || encoder.encode(fontName).length > 1024
    || typeof bold !== 'boolean' || typeof italic !== 'boolean' || !Number.isFinite(ascent)
    || !Number.isFinite(descent) || !(ascent + descent > 0) || !Array.isArray(widths) || widths.length > 65_536) {
    throw new TypeError('Invalid PDF native font metrics.')
  }
  let previous = -1
  const entries = widths.map(entry => {
    const [code, width] = entry
    if (!Array.isArray(entry) || entry.length !== 2 || !Number.isInteger(code) || code <= previous
      || code > 0x10ffff || code >= 0xd800 && code <= 0xdfff || !Number.isFinite(width)) {
      throw new TypeError('Invalid PDF native glyph width.')
    }
    previous = code
    return Object.freeze([code, width] as const)
  })
  return Object.freeze({ fontName, bold, italic, ascent, descent, widths: Object.freeze(entries) })
}

export interface PdfContentObjectInput {
  readonly nativeMetrics?: PdfNativeTextMetrics
  kind: PdfContentObjectKind
  bounds: PdfAnnotationBounds
  angle?: number
  fill?: PdfAnnotationColor | null
  stroke?: PdfAnnotationColor | null
  lineWidth?: number
  text?: string
  fontName?: string
  fontSize?: number
  autoFit?: PdfTextAutoFit
  /** Physical points retained when an automatically resized paragraph becomes shorter. */
  autoFitMinHeight?: number
  /** Percentage horizontal text scale; the root fallback is 100. */
  horizontalScale?: number
  /** Physical PDF points, including negative character spacing. */
  charSpacing?: number
  bold?: boolean
  italic?: boolean
  underline?: boolean
  strikeout?: boolean
  baseline?: PdfTextBaseline
  textBackgroundColor?: PdfAnnotationColor | null
  textColor?: PdfAnnotationColor
  alignment?: PdfContentAlignment
  wrap?: boolean
  direction?: PdfContentDirection
  flipX?: boolean
  /** Reflection in the authored vertical axis; omitted in older snapshots. */
  flipY?: boolean
  /** Whether the object is painted and eligible for hit testing. */
  visible?: boolean
  /** Whether content edits and layer changes are blocked. */
  locked?: boolean
  image?: PdfContentImage | null
  dividerStyle?: PdfDividerStrokeStyle
  body?: PdfStructuredContent
  wordArt?: Partial<PdfWordArtStyle>
  chart?: PdfChartData
}

/** Displayed page geometry for a transient render; it never changes the model. */
export interface PdfContentObjectTransformPreview {
  readonly objectId: string
  readonly bounds: PdfAnnotationBounds
  readonly angle: number
}

type NormalizedPdfContentObject = Required<Omit<PdfContentObjectInput, 'dividerStyle' | 'body' | 'wordArt' | 'chart' | 'underline' | 'strikeout' | 'baseline' | 'textBackgroundColor' | 'flipY' | 'visible' | 'locked' | 'horizontalScale' | 'charSpacing' | 'nativeMetrics' | 'autoFit' | 'autoFitMinHeight'>>
  & Pick<PdfContentObjectInput, 'dividerStyle' | 'body' | 'chart' | 'underline' | 'strikeout' | 'baseline' | 'textBackgroundColor' | 'flipY' | 'visible' | 'locked' | 'horizontalScale' | 'charSpacing' | 'nativeMetrics' | 'autoFit' | 'autoFitMinHeight'> & { readonly wordArt?: PdfWordArtStyle }

export interface PdfContentObject extends NormalizedPdfContentObject {
  readonly id: string
  readonly basisRotation: PdfPage['rotation']
}

export interface NativePdfContentObject extends Omit<PdfContentObject, 'basisRotation'> {
  readonly sourceIndex: number
  readonly rotation: PdfPage['rotation']
  readonly basisRotation?: PdfPage['rotation'] | null
}

const encoder = new TextEncoder()
export const MAX_PAGE_CONTENT_OBJECTS = 512
/** Shared with office-pdf content_images::MAX_ASSETS, across all pages. */
export const MAX_PDF_IMAGE_ASSETS = 512
export const MAX_PDF_CONTENT_OBJECTS = 8192
export const MAX_PDF_CONTENT_TEXT = 2 * 1024 * 1024
export const MAX_PDF_IMAGE_BYTES = 16 * 1024 * 1024

function normalizedPoint(value: unknown): value is number {
  return typeof value === 'number' && Number.isFinite(value) && value >= 0 && value <= 1
}

function color(value: unknown, nullable: boolean): PdfAnnotationColor | null {
  if (nullable && value === null) return null
  if (!Array.isArray(value) || value.length !== 3 || !value.every(normalizedPoint)) throw new TypeError('Invalid PDF object color.')
  return Object.freeze([value[0], value[1], value[2]])
}

export function pdfDividerStrokeColor(value?: string | readonly number[]): PdfAnnotationColor {
  if (value === undefined) return DEFAULT_DIVIDER_COLOR
  if (typeof value !== 'string') return color(value, false)!
  if (!/^#(?:[\da-f]{3}|[\da-f]{6})$/i.test(value)) throw new TypeError('Invalid PDF divider stroke color.')
  const hex = value.length === 4 ? Array.from(value.slice(1), digit => digit + digit).join('') : value.slice(1)
  return Object.freeze([0, 2, 4].map(offset => Number.parseInt(hex.slice(offset, offset + 2), 16) / 255) as [number, number, number])
}

export function normalizePdfDividerStyle(value: Partial<PdfDividerStrokeStyle> = {}): PdfDividerStrokeStyle {
  if (!value || typeof value !== 'object' || Array.isArray(value)) throw new TypeError('Invalid PDF divider stroke style.')
  const { opacity = 1, dash = [], dashPhase = 0, lineCap = 'butt', lineJoin = 'miter', miterLimit = 10 } = value
  if (!normalizedPoint(opacity) || !Array.isArray(dash) || dash.length > 32 || !Number.isFinite(dashPhase) || dashPhase < 0 || dashPhase > 1e6
    || !['butt', 'round', 'square'].includes(lineCap) || !['miter', 'round', 'bevel'].includes(lineJoin)
    || !Number.isFinite(miterLimit) || miterLimit < 1 || miterLimit > 1e6) throw new TypeError('Invalid PDF divider stroke style.')
  const pattern = [...dash]
  if (pattern.some(value => !Number.isFinite(value) || value < 0 || value > 1e6) || pattern.length > 0 && pattern.every(value => value === 0)) {
    throw new TypeError('Invalid PDF divider dash pattern.')
  }
  return Object.freeze({ opacity, dash: Object.freeze(pattern), dashPhase, lineCap, lineJoin, miterLimit })
}

export function pdfObjectInteractive(object: Pick<PdfContentObject, 'visible' | 'locked'>): boolean {
  return object.visible !== false && !object.locked
}

export function contentObjectId(value: unknown): value is string {
  return typeof value === 'string' && !!value.trim() && value.length <= 256 && encoder.encode(value).length <= 256
}

function normalizedGeometry(kind: PdfContentObjectKind, bounds: PdfAnnotationBounds, angle = 0) {
  if (!objectKinds.includes(kind)
    || !Array.isArray(bounds) || bounds.length !== 4
    || !bounds.every(point => typeof point === 'number' && Number.isFinite(point) && Math.abs(point) <= 1e6)) {
    throw new TypeError('Invalid PDF object bounds or type.')
  }
  const width = bounds[2] - bounds[0], height = bounds[3] - bounds[1]
  if (kind === PdfObjectKind.LINE ? width < 0 || height < 0 || width + height <= 0 : width <= 0 || height <= 0) {
    throw new TypeError('Invalid PDF object bounds.')
  }
  if (!Number.isFinite(angle)) throw new TypeError('Invalid PDF object appearance or text.')
  return { bounds: Object.freeze([...bounds]) as PdfAnnotationBounds, angle: ((angle % 360) + 360) % 360 }
}

export function normalizeContentObject(input: PdfContentObjectInput): NormalizedPdfContentObject {
  if (!input) throw new TypeError('Invalid PDF object bounds or type.')
  const geometry = normalizedGeometry(input.kind, input.bounds, input.angle)
  const {
    kind, angle = 0, lineWidth = 1, text: inputText = '', fontName = 'Helvetica', fontSize = 12,
    bold = false, italic = false, underline = false, strikeout = false, alignment = 'left', wrap = true, direction = 'ltr', flipX = false, flipY = false,
    visible = true, locked = false,
  } = input
  let text = inputText
  const fill = color(input.fill === undefined ? kind === PdfObjectKind.RECTANGLE || kind === PdfObjectKind.ELLIPSE ? [0.88, 0.92, 1] : null : input.fill, true)
  const stroke = kind === PdfObjectKind.DIVIDER && input.stroke === undefined ? DEFAULT_DIVIDER_COLOR
    : color(input.stroke === undefined ? kind === PdfObjectKind.TEXT || kind === PdfObjectKind.IMAGE || pdfStructuredKind(kind) ? null : [0.2, 0.3, 0.5] : input.stroke, true)
  const textColor = color(input.textColor ?? [0, 0, 0], false)!
  const textBackgroundColor = input.textBackgroundColor === undefined ? undefined : color(input.textBackgroundColor, true)
  const baseline = input.baseline
  const { horizontalScale, charSpacing } = input
  const { autoFit, autoFitMinHeight } = input
  if (!Number.isFinite(angle) || !Number.isFinite(lineWidth) || lineWidth < 0 || lineWidth > 72
    || typeof text !== 'string' || text.length > 65_536 || encoder.encode(text).length > 65_536
    || typeof fontName !== 'string' || !fontName.trim() || fontName.length > 1024 || encoder.encode(fontName).length > 1024
    || !Number.isFinite(fontSize) || fontSize < 1 || fontSize > 288
    || horizontalScale !== undefined && !Number.isFinite(horizontalScale)
    || charSpacing !== undefined && !Number.isFinite(charSpacing)
    || autoFit !== undefined && !['none', 'shrinkText', 'resizeShape'].includes(autoFit)
    || autoFitMinHeight !== undefined && (!Number.isFinite(autoFitMinHeight) || autoFitMinHeight < 0 || autoFitMinHeight > 1e6)
    || (autoFit !== undefined || autoFitMinHeight !== undefined) && (kind !== PdfObjectKind.TEXT && kind !== PdfObjectKind.PARAGRAPH && kind !== PdfObjectKind.LIST || input.wordArt !== undefined)
    || ![bold, italic, underline, strikeout, wrap, flipX, flipY, visible, locked].every(value => typeof value === 'boolean')
    || baseline !== undefined && !['normal', 'subscript', 'superscript'].includes(baseline)
    || !['left', 'center', 'right', 'justify'].includes(alignment) || !['ltr', 'rtl', 'vertical'].includes(direction)) {
    throw new TypeError('Invalid PDF object appearance or text.')
  }
  const image = input.image ?? null
  if (pdfStructuredKind(kind) ? input.body?.kind !== kind || text.length > 0
    : input.body !== undefined && (kind !== PdfObjectKind.TEXT || input.wordArt !== undefined || input.body.kind !== PdfObjectKind.PARAGRAPH)) {
    throw new TypeError('Structured PDF content must match the page object kind.')
  }
  const body = input.body === undefined ? undefined : normalizePdfStructuredContent(input.body)
  if (kind === PdfObjectKind.TEXT && body?.kind === PdfObjectKind.PARAGRAPH) {
    text = pdfTextBoxText(body)
    if (text.length > 65_536 || encoder.encode(text).length > 65_536) throw new RangeError('PDF text-box story exceeds the text limit.')
  }
  if (input.wordArt !== undefined && kind !== PdfObjectKind.TEXT) throw new TypeError('PDF WordArt requires a text object.')
  const wordArt = input.wordArt === undefined ? undefined : normalizePdfWordArt(input.wordArt)
  if (input.chart !== undefined && (kind !== PdfObjectKind.RECTANGLE || text)) throw new TypeError('PDF chart data requires a rectangle object.')
  const chart = input.chart === undefined ? undefined : normalizePdfChart(input.chart)
  const dividerStyle = kind === PdfObjectKind.DIVIDER ? normalizePdfDividerStyle(input.dividerStyle) : undefined
  if (kind === PdfObjectKind.DIVIDER && (fill || lineWidth <= 0 || text) || kind !== PdfObjectKind.DIVIDER && input.dividerStyle !== undefined) {
    throw new TypeError('A PDF divider requires an unfilled vector with a positive stroke width.')
  }
  if (kind === PdfObjectKind.IMAGE) {
    if (!image || !contentObjectId(image.assetId) || !Number.isSafeInteger(image.width) || !Number.isSafeInteger(image.height)
      || image.width < 1 || image.height < 1 || image.width * image.height > 8_000_000
      || !Array.isArray(image.crop) || image.crop.length !== 4 || !image.crop.every(normalizedPoint)
      || image.crop[0] >= image.crop[2] || image.crop[1] >= image.crop[3]
      || image.imageSourceType !== undefined && !isPdfImageSourceType(image.imageSourceType)
      || image.opacity !== undefined && !normalizedPoint(image.opacity)
      || image.visualSignature !== undefined && !['drawn', 'typed', 'image'].includes(image.visualSignature)) {
      throw new TypeError('Invalid PDF image source or crop.')
    }
  } else if (image) throw new TypeError('PDF image data requires an image object.')
  return Object.freeze({ kind, ...geometry,
    ...(input.nativeMetrics === undefined ? {} : { nativeMetrics: normalizeNativeMetrics(input.nativeMetrics, kind) }),
    fill, stroke, lineWidth, text, fontName, fontSize, bold, italic, underline, strikeout, textColor, alignment, wrap, direction, flipX,
    ...(input.visible === undefined ? {} : { visible }), ...(input.locked === undefined ? {} : { locked }),
    ...(baseline === undefined ? {} : { baseline }), ...(textBackgroundColor === undefined ? {} : { textBackgroundColor }),
    ...(horizontalScale === undefined ? {} : { horizontalScale }), ...(charSpacing === undefined ? {} : { charSpacing }),
    ...(autoFit === undefined ? {} : { autoFit }), ...(autoFitMinHeight === undefined ? {} : { autoFitMinHeight }),
    ...(input.flipY !== undefined ? { flipY } : {}),
    image: image ? Object.freeze({ ...image, crop: Object.freeze([...image.crop]) as PdfAnnotationBounds }) : null,
    ...(dividerStyle ? { dividerStyle } : {}), ...(body ? { body } : {}), ...(wordArt ? { wordArt } : {}), ...(chart ? { chart } : {}) })
}

export function rotateContentBounds(bounds: PdfAnnotationBounds, from: PdfPage['rotation'], to: PdfPage['rotation']): PdfAnnotationBounds {
  const delta = (to - from + 360) % 360
  const transform = ([x, y]: PdfPoint): PdfPoint => delta === 90 ? [1 - y, x] : delta === 180 ? [1 - x, 1 - y] : delta === 270 ? [y, 1 - x] : [x, y]
  const a = transform([bounds[0], bounds[1]]), b = transform([bounds[2], bounds[3]])
  return [Math.min(a[0], b[0]), Math.min(a[1], b[1]), Math.max(a[0], b[0]), Math.max(a[1], b[1])]
}

/** Keep large bodies, chart data and image sources shared with the immutable page. */
export function previewContentObjectTransform(page: Pick<PdfPage, 'rotation'>, objects: readonly PdfContentObject[],
  preview: PdfContentObjectTransformPreview): readonly PdfContentObject[] {
  if (!preview || typeof preview !== 'object' || Array.isArray(preview) || !contentObjectId(preview.objectId)
    || typeof preview.angle !== 'number') throw new TypeError('Invalid PDF object transform preview.')
  const object = objects.find(candidate => candidate.id === preview.objectId)
  if (!object || !pdfObjectInteractive(object)) throw new RangeError('PDF preview object not found.')
  const geometry = normalizedGeometry(object.kind, preview.bounds, preview.angle)
  const transformed = Object.freeze({ ...object, angle: geometry.angle,
    bounds: Object.freeze(rotateContentBounds(geometry.bounds, page.rotation, object.basisRotation)) })
  return Object.freeze(objects.map(candidate => candidate === object ? transformed : candidate))
}

/** Stored bounds stay in the page rotation where the object was authored. */
export function storedContentObjects(page: PdfPage, source: readonly NativePdfContentObject[]): readonly PdfContentObject[] {
  if (page.contentObjects !== undefined && page.sourceContentObjectIds !== undefined) return page.contentObjects
  const objects = source.map(({ sourceIndex: _source, rotation, basisRotation, ...object }) => ({
    ...object, basisRotation: basisRotation ?? rotation,
  }))
  if (page.contentObjects === undefined) return objects
  const authored = new Set(page.contentObjects.map(object => object.id))
  return [...objects.filter(object => object.id.startsWith('native-') && !authored.has(object.id)), ...page.contentObjects]
}

/** The page projection includes hidden objects so that ids and stacking order stay stable. */
export function visibleContentObjects(page: PdfPage, source: readonly NativePdfContentObject[]): readonly PdfContentObject[] {
  return storedContentObjects(page, source).map(object => ({
    ...object, bounds: rotateContentBounds(object.bounds, object.basisRotation, page.rotation),
  }))
}

export function validateContentObjectEdits(pages: readonly PdfPage[]): void {
  let count = 0, bytes = 0
  for (const page of pages) {
    if (page.sourceContentObjectIds !== undefined && (!Array.isArray(page.sourceContentObjectIds)
      || page.sourceContentObjectIds.length > MAX_PAGE_CONTENT_OBJECTS || !page.sourceContentObjectIds.every(contentObjectId)
      || new Set(page.sourceContentObjectIds).size !== page.sourceContentObjectIds.length)) {
      throw new TypeError('Invalid PDF source content identities.')
    }
    const objects = page.contentObjects
    if (!objects) continue
    count += objects.length
    if (objects.length > MAX_PAGE_CONTENT_OBJECTS || count > MAX_PDF_CONTENT_OBJECTS) throw new RangeError('PDF content object limit exceeded.')
    for (const object of objects) {
      // A text-box compatibility value mirrors its canonical story. Count the
      // story once here; actual serialized/Worker/WASM copies remain metered.
      bytes += encoder.encode(object.id).length + (object.kind === PdfObjectKind.TEXT && object.body ? 0 : encoder.encode(object.text).length)
        + encoder.encode(object.fontName).length
      if (object.nativeMetrics) bytes += encoder.encode(object.nativeMetrics.fontName).length + object.nativeMetrics.widths.length * 16
      if (object.body) bytes += pdfStructuredBytes(object.body)
      if (object.wordArt) bytes += encoder.encode(JSON.stringify(object.wordArt)).length
      if (object.chart) bytes += encoder.encode(JSON.stringify(object.chart)).length
    }
    if (bytes > MAX_PDF_CONTENT_TEXT) throw new RangeError('PDF content object text budget exceeded.')
  }
}

export function contentImageAssets(pages: readonly Pick<PdfPage, 'contentObjects' | 'annotations'>[], available: ReadonlyMap<string, PdfContentImageAsset>): readonly PdfContentImageAsset[] {
  const selected = new Map<string, PdfContentImageAsset>()
  let bytes = 0
  const retain = (id: string | undefined, required: boolean) => {
    if (!id || selected.has(id)) return
    const asset = available.get(id)
    if (!asset) {
      if (required) throw new TypeError('Missing image stamp resource.')
      return // Existing page images can refer to embedded PDF objects.
    }
    if (selected.size >= MAX_PDF_IMAGE_ASSETS) throw new RangeError('PDF image resource count exceeded.')
    bytes += asset.blob.size
    if (bytes > MAX_PDF_IMAGE_BYTES) throw new RangeError('PDF image sources exceed the document budget.')
    selected.set(id, asset)
  }
  for (const page of pages) {
    for (const object of page.contentObjects ?? []) retain(object.image?.assetId, false)
    for (const stamp of page.annotations ?? []) retain(stamp.stampImageAssetId, true)
  }
  return [...selected.values()]
}
import { normalizePdfChart, type PdfChartData } from './pdf-chart.ts'
