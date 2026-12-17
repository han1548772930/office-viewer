import { PdfAnnotationType, isPdfMarker } from './pdf-kinds.ts'
import { normalizePdfMentions, pdfMentionBytes, type PdfAnnotationMention } from './pdf-annotation-mentions.ts'
import { normalizePdfDividerStyle, type PdfDividerStrokeStyle } from './pdf-content-object-model.ts'
import type { PdfPage } from './pdf-page-plan.ts'
import { PDF_BUILTIN_STAMPS, PDF_CUSTOM_IMAGE_STAMP } from './pdf-stamps.ts'

export type PdfAnnotationKind = typeof PdfAnnotationType[keyof typeof PdfAnnotationType]
export type PdfPoint = readonly [number, number]
export type PdfAnnotationBounds = readonly [number, number, number, number]
export type PdfAnnotationQuad = readonly [PdfPoint, PdfPoint, PdfPoint, PdfPoint]
export type PdfAnnotationColor = readonly [number, number, number]

export interface PdfAnnotationPaint {
  readonly color?: PdfAnnotationColor
  readonly inheritOpacity: boolean
  readonly style: PdfDividerStrokeStyle
}

/** Editable frame before reflection and rotation. Native points are already projected. */
export interface PdfAnnotationFrame {
  readonly bounds: PdfAnnotationBounds
  readonly angle: number
  readonly flipX: boolean
  readonly flipY: boolean
}

/** Annotation coordinates are relative to the visible page, with the origin at its top left. */
export interface PdfAnnotationInput {
  kind: PdfAnnotationKind
  paint?: PdfAnnotationPaint
  frame?: PdfAnnotationFrame
  visible?: boolean
  locked?: boolean
  bounds: PdfAnnotationBounds
  quads?: readonly PdfAnnotationQuad[]
  strokes?: readonly (readonly PdfPoint[])[]
  color?: PdfAnnotationColor
  lineWidth?: number
  opacity?: number
  content?: string
  mentions?: readonly PdfAnnotationMention[]
  author?: string
  parentId?: string
  /** Native review replies update the parent comment's resolved state. */
  reviewState?: 'completed' | 'none'
  stampImageAssetId?: string
  stampName?: string
  stampDate?: string
}

export interface PdfAnnotation extends Required<Omit<PdfAnnotationInput, 'mentions' | 'parentId' | 'reviewState' | 'stampImageAssetId' | 'stampName' | 'stampDate' | 'visible' | 'locked' | 'frame' | 'paint'>> {
  readonly paint?: PdfAnnotationPaint
  readonly frame?: PdfAnnotationFrame
  readonly visible?: boolean
  readonly locked?: boolean
  readonly readOnly?: boolean
  /** False for a foreign stamp without a usable appearance. Never persisted in edits. */
  readonly stampTransformable?: false
  /** False for a note with an unsupported embedded appearance. */
  readonly noteTransformable?: false
  readonly id: string
  readonly mentions?: readonly PdfAnnotationMention[]
  readonly parentId?: string
  readonly reviewState?: PdfAnnotationInput['reviewState']
  readonly resolved?: boolean
  readonly stampImageAssetId?: string
  readonly stampName?: string
  readonly stampDate?: string
}

/** Preserve the author's coordinate basis when the page is rotated later. */
export interface PdfAuthoredAnnotation extends PdfAnnotation {
  readonly rotation: PdfPage['rotation']
}

export interface NativePdfAnnotation extends Omit<PdfAuthoredAnnotation, 'parentId'> {
  readonly sourceIndex: number
  readonly ordinal: number
  readonly parentOrdinal?: number | null
}

export interface NativePdfAnnotationEdit extends PdfAnnotation {
  readonly replaceOrdinal?: number
  readonly stateOnly?: boolean
}

export const MAX_PDF_ANNOTATION_EDITS = 16_000
export const MAX_PAGE_ANNOTATION_EDITS = 1024
export const MAX_PDF_ANNOTATION_POINTS = 131_072
export const MAX_PDF_ANNOTATION_TEXT = 2 * 1024 * 1024
const MAX_POINTS = 16_384
export const MAX_PDF_NOTE_BYTES = 65_536
const kinds = Object.values(PdfAnnotationType)
const encoder = new TextEncoder()

function unit(value: unknown): value is number {
  return typeof value === 'number' && Number.isFinite(value) && value >= 0 && value <= 1
}

function tuple(value: unknown, length: number): value is number[] {
  return Array.isArray(value) && value.length === length && value.every(unit)
}

export function validAnnotationId(value: unknown): value is string {
  return typeof value === 'string' && value.trim().length > 0 && value.length <= 256 && encoder.encode(value).length <= 256
}

function text(value: unknown, maxBytes = MAX_PDF_NOTE_BYTES): value is string {
  return typeof value === 'string' && value.length <= maxBytes && encoder.encode(value).length <= maxBytes
}

function point(value: unknown): PdfPoint {
  if (!tuple(value, 2)) throw new TypeError('Invalid PDF annotation point.')
  return Object.freeze([value[0]!, value[1]!])
}

function quad(value: unknown): PdfAnnotationQuad {
  if (!Array.isArray(value) || value.length !== 4) throw new TypeError('Invalid PDF annotation quadrilateral.')
  return Object.freeze([point(value[0]), point(value[1]), point(value[2]), point(value[3])])
}

/** Authoring defaults from Univer 1.6.3 pdfs-ui Rb and PDF_EDITOR_DEFAULT_INK_COLOR. */
export function pdfDefaultAnnotationAppearance(kind: PdfAnnotationKind): { color: PdfAnnotationColor; opacity: number; lineWidth: number } {
  const lineWidth = 1.5
  switch (kind) {
    case PdfAnnotationType.HIGHLIGHT: return { color: [250 / 255, 204 / 255, 21 / 255], opacity: .35, lineWidth }
    case PdfAnnotationType.UNDERLINE: return { color: [22 / 255, 163 / 255, 74 / 255], opacity: 1, lineWidth }
    case PdfAnnotationType.STRIKEOUT: return { color: [220 / 255, 38 / 255, 38 / 255], opacity: 1, lineWidth }
    case PdfAnnotationType.INK: return { color: [37 / 255, 99 / 255, 235 / 255], opacity: 1, lineWidth }
    case PdfAnnotationType.TEXT: return { color: [1, .8, 0], opacity: 1, lineWidth }
    default: return { color: [.85, .13, .13], opacity: 1, lineWidth }
  }
}

export function normalizeAnnotation(input: PdfAnnotationInput): Omit<PdfAnnotation, 'id'> {
  if (!input || !kinds.includes(input.kind) || !tuple(input.bounds, 4)
    || input.bounds[0] >= input.bounds[2] || input.bounds[1] >= input.bounds[3]) {
    throw new TypeError('Invalid PDF annotation bounds or kind.')
  }
  const { kind } = input
  const stampName = input.stampName ?? (kind === PdfAnnotationType.STAMP ? 'Draft' : undefined)
  const stampDate = input.stampDate ?? undefined
  const { stampImageAssetId } = input
  if (stampImageAssetId !== undefined && (kind !== PdfAnnotationType.STAMP || stampName !== PDF_CUSTOM_IMAGE_STAMP
    || typeof stampImageAssetId !== 'string' || !validAnnotationId(stampImageAssetId))) throw new TypeError('Invalid PDF stamp image asset.')
  if (kind !== PdfAnnotationType.STAMP && (stampName !== undefined || stampDate !== undefined)
    || kind === PdfAnnotationType.STAMP && (typeof stampName !== 'string' || !validAnnotationId(stampName))
    || stampDate !== undefined && (!stampName?.startsWith('D_') || !/^\d{4}-(?:0[1-9]|1[0-2])-(?:0[1-9]|[12]\d|3[01])$/.test(stampDate))) {
    throw new TypeError('Invalid PDF stamp name or date.')
  }
  const stamp = kind === PdfAnnotationType.STAMP ? PDF_BUILTIN_STAMPS.find(entry => entry.name === stampName) : undefined
  const appearance = pdfDefaultAnnotationAppearance(kind)
  const color = input.color ?? stamp?.color ?? appearance.color
  const opacity = input.opacity ?? appearance.opacity
  const lineWidth = input.lineWidth ?? appearance.lineWidth
  const content = input.content ?? '', author = input.author ?? ''
  const reviewState = input.reviewState
  if (input.visible !== undefined && typeof input.visible !== 'boolean'
    || input.locked !== undefined && typeof input.locked !== 'boolean'
    || reviewState !== undefined && (input.visible !== undefined || input.locked !== undefined)
    || !tuple(color, 3) || !unit(opacity) || typeof lineWidth !== 'number' || !Number.isFinite(lineWidth)
    || lineWidth < 0 || lineWidth > 72 || !text(content) || !text(author, 1024)
    || input.parentId !== undefined && (kind !== PdfAnnotationType.TEXT || !validAnnotationId(input.parentId))
    || reviewState !== undefined && (kind !== PdfAnnotationType.TEXT || !input.parentId || reviewState !== 'completed' && reviewState !== 'none')) {
    throw new TypeError('Invalid PDF annotation appearance or content.')
  }
  const mentions = normalizePdfMentions(content, input.mentions)
  if (mentions && (kind !== PdfAnnotationType.TEXT || reviewState !== undefined)) throw new TypeError('Only PDF notes can contain mentions.')
  const { bounds, frame, paint } = input
  if (paint !== undefined && (!paint || kind === PdfAnnotationType.TEXT || kind === PdfAnnotationType.STAMP || !paint.style
    || paint.color !== undefined && !tuple(paint.color, 3) || typeof paint.inheritOpacity !== 'boolean')) {
    throw new TypeError('Invalid PDF annotation stroke.')
  }
  if (frame !== undefined && (!frame || input.parentId !== undefined || !tuple(frame.bounds, 4)
    || frame.bounds[0] >= frame.bounds[2] || frame.bounds[1] >= frame.bounds[3] || !Number.isFinite(frame.angle)
    || Math.abs(frame.angle) >= 360 || typeof frame.flipX !== 'boolean' || typeof frame.flipY !== 'boolean')) {
    throw new TypeError('Invalid PDF annotation frame.')
  }
  const sourceQuads = input.quads ?? (isPdfMarker(kind) ? [[
    [bounds[0], bounds[1]], [bounds[2], bounds[1]], [bounds[0], bounds[3]], [bounds[2], bounds[3]],
  ]] : [])
  const sourceStrokes = input.strokes ?? []
  if (!Array.isArray(sourceQuads) || sourceQuads.length > 1024 || !Array.isArray(sourceStrokes)
    || sourceStrokes.length > 256) throw new RangeError('PDF annotation point limit exceeded.')
  const quads = Object.freeze(sourceQuads.map(quad))
  let points = quads.length * 4
  const strokes = Object.freeze(sourceStrokes.map(stroke => {
    if (!Array.isArray(stroke) || stroke.length < 2 || (points += stroke.length) > MAX_POINTS) {
      throw new RangeError('Invalid PDF ink stroke.')
    }
    return Object.freeze(stroke.map(point))
  }))
  if ((kind === PdfAnnotationType.INK) !== (strokes.length > 0) || isPdfMarker(kind) !== (quads.length > 0)) {
    throw new TypeError('Invalid PDF annotation geometry.')
  }
  return Object.freeze({
    kind, bounds: Object.freeze([...bounds]) as PdfAnnotationBounds, quads, strokes,
    ...(paint && { paint: Object.freeze({ inheritOpacity: paint.inheritOpacity, style: normalizePdfDividerStyle(paint.style),
      ...(paint.color && { color: Object.freeze([...paint.color]) as PdfAnnotationColor }) }) }),
    ...(frame && { frame: Object.freeze({ bounds: Object.freeze([...frame.bounds]) as PdfAnnotationBounds,
      angle: frame.angle, flipX: frame.flipX, flipY: frame.flipY }) }),
    ...(input.visible === undefined ? {} : { visible: input.visible }),
    ...(input.locked === undefined ? {} : { locked: input.locked }),
    color: Object.freeze([...color]) as PdfAnnotationColor, opacity, lineWidth, content, author,
    ...(mentions && { mentions }),
    ...(input.parentId ? { parentId: input.parentId } : {}),
    ...(reviewState !== undefined ? { reviewState } : {}),
    ...(stampName ? { stampName } : {}),
    ...(stampImageAssetId && { stampImageAssetId }),
    ...(stampDate ? { stampDate } : {}),
  })
}

export function rotateAnnotation(annotation: PdfAuthoredAnnotation, rotation: PdfPage['rotation']): PdfAnnotation {
  const { rotation: original, ...value } = annotation
  const delta = (rotation - original + 360) % 360
  if (!delta) return value
  const transform = ([x, y]: PdfPoint): PdfPoint => delta === 90 ? [1 - y, x] : delta === 180 ? [1 - x, 1 - y] : [y, 1 - x]
  const { bounds, frame } = annotation
  const corners = [[bounds[0], bounds[1]], [bounds[2], bounds[1]], [bounds[0], bounds[3]], [bounds[2], bounds[3]]] as const
  const transformed = corners.map(transform)
  const xs = transformed.map(([x]) => x), ys = transformed.map(([, y]) => y)
  return {
    ...value,
    ...(frame && { frame: rotatedFrame(frame, transform, delta) }),
    bounds: [Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)],
    quads: annotation.quads.map(quad => [transform(quad[0]), transform(quad[1]), transform(quad[2]), transform(quad[3])]),
    strokes: annotation.strokes.map(stroke => stroke.map(transform)),
  }
}

function rotatedFrame(frame: PdfAnnotationFrame, transform: (point: PdfPoint) => PdfPoint, delta: number): PdfAnnotationFrame {
  const [l, t, r, b] = frame.bounds
  const [x1, y1] = transform([l, t]), [x2, y2] = transform([r, b])
  // Conjugating a reflection by a page quarter-turn exchanges the local axes.
  return { angle: frame.angle, flipX: delta % 180 ? frame.flipY : frame.flipX, flipY: delta % 180 ? frame.flipX : frame.flipY,
    bounds: [Math.min(x1, x2), Math.min(y1, y2), Math.max(x1, x2), Math.max(y1, y2)] }
}

export function annotationCost(annotation: PdfAnnotation): { points: number; text: number } {
  return {
    points: annotation.quads.length * 4 + annotation.strokes.reduce((count, stroke) => count + stroke.length, 0),
    text: pdfMentionBytes(annotation.mentions) + encoder.encode(annotation.id).length + encoder.encode(annotation.content).length + encoder.encode(annotation.author).length
      + (annotation.parentId ? encoder.encode(annotation.parentId).length : 0)
      + (annotation.stampImageAssetId ? encoder.encode(annotation.stampImageAssetId).length : 0)
      + (annotation.stampName ? encoder.encode(annotation.stampName).length : 0) + (annotation.stampDate?.length ?? 0),
  }
}

function validateIconEnvelope(page: PdfPage, item: PdfAuthoredAnnotation): void {
  if (item.kind !== PdfAnnotationType.STAMP && item.kind !== PdfAnnotationType.TEXT || !item.frame) return
  const [width, height] = item.rotation % 180 ? [page.height, page.width] : [page.width, page.height]
  const [l, t, r, b] = item.frame.bounds, radians = item.frame.angle * Math.PI / 180
  const cos = Math.abs(Math.cos(radians)), sin = Math.abs(Math.sin(radians))
  const dx = (r - l) * cos + (b - t) * sin * height / width
  const dy = (b - t) * cos + (r - l) * sin * width / height
  const expected = [l + r - dx, t + b - dy, l + r + dx, t + b + dy]
  if (expected.some((value, index) => !Number.isFinite(value) || Math.abs(value / 2 - item.bounds[index]!) > 1e-7)) {
    throw new RangeError('Inconsistent PDF annotation frame and bounds.')
  }
}

export function validateAnnotationEdits(pages: readonly PdfPage[]): void {
  let edits = 0, points = 0, text = 0, ordered = 0
  for (const page of pages) {
    const count = (page.annotations?.length ?? 0) + (page.removedAnnotations?.length ?? 0)
    edits += count
    ordered += page.annotationOrder?.length ?? 0
    if ((page.annotationOrder?.length ?? 0) > MAX_PAGE_ANNOTATION_EDITS || ordered > MAX_PDF_ANNOTATION_EDITS) {
      throw new RangeError('PDF annotation order limit exceeded.')
    }
    if (count > MAX_PAGE_ANNOTATION_EDITS || edits > MAX_PDF_ANNOTATION_EDITS) throw new RangeError('PDF annotation edit limit exceeded.')
    for (const annotation of page.annotations ?? []) {
      validateIconEnvelope(page, annotation)
      const cost = annotationCost(annotation)
      points += cost.points
      text += cost.text
    }
    if (points > MAX_PDF_ANNOTATION_POINTS || text > MAX_PDF_ANNOTATION_TEXT) throw new RangeError('PDF annotation edit data limit exceeded.')
  }
}

export function visibleAnnotations(page: PdfPage, native: readonly NativePdfAnnotation[]): readonly PdfAnnotation[] {
  const nativeByOrdinal = new Map(native.map(annotation => [annotation.ordinal, annotation.id]))
  const removed = new Set(page.removedAnnotations)
  const replacements = new Set(page.annotations?.map(item => item.id))
  const annotations = new Map<string, PdfAnnotation>()
  const reviewStates = new Map<string, boolean>()
  for (const { sourceIndex: _source, ordinal: _ordinal, parentOrdinal, ...annotation } of native) {
    if (annotation.resolved !== undefined) reviewStates.set(annotation.id, annotation.resolved)
    // Keep the original slot for replacements, including flag-only edits.
    if (removed.has(annotation.id) && !replacements.has(annotation.id)) continue
    const parentId = parentOrdinal == null ? undefined : nativeByOrdinal.get(parentOrdinal)
    annotations.set(annotation.id, rotateAnnotation({ ...annotation, parentId }, page.rotation))
  }
  for (const annotation of page.annotations ?? []) {
    if (annotation.reviewState !== undefined && annotation.parentId) {
      reviewStates.set(annotation.parentId, annotation.reviewState === 'completed')
    } else {
      const original = annotations.get(annotation.id)
      const current = rotateAnnotation(annotation, page.rotation)
      annotations.set(annotation.id, original?.noteTransformable === false ? { ...current, noteTransformable: false }
        : original?.stampTransformable === false && original.stampName === current.stampName
        ? { ...current, stampTransformable: false } : current)
    }
  }
  // A native reply can be omitted from the writer's returned inventory if its
  // parent's annotation falls outside the crop. Only filter explicitly removed
  // threads here, including replies underneath an authored or native reply.
  const hidden = new Set([...removed].filter(id => !annotations.has(id)))
  let changed = true
  while (changed) {
    changed = false
    for (const annotation of annotations.values()) {
      if (annotation.parentId && hidden.has(annotation.parentId) && !hidden.has(annotation.id)) {
        hidden.add(annotation.id)
        changed = true
      }
    }
  }
  const listed = Array.from(annotations.values()).filter(annotation => !hidden.has(annotation.id))
  if (page.annotationOrder?.length) {
    const positions = new Map(page.annotationOrder.map((id, index) => [id, index]))
    listed.sort((a, b) => (positions.get(a.id) ?? Infinity) - (positions.get(b.id) ?? Infinity))
  }
  return listed.map(annotation =>
    reviewStates.has(annotation.id) ? { ...annotation, resolved: reviewStates.get(annotation.id) } : annotation)
}

export function annotationThread(annotations: readonly PdfAnnotation[], ids: string | readonly string[]): ReadonlySet<string> {
  const children = new Map<string, string[]>()
  for (const annotation of annotations) {
    if (!annotation.parentId) continue
    const replies = children.get(annotation.parentId) ?? []
    replies.push(annotation.id)
    children.set(annotation.parentId, replies)
  }
  const pending = typeof ids === 'string' ? [ids] : [...ids]
  const result = new Set(pending)
  while (pending.length) {
    for (const child of children.get(pending.pop()!) ?? []) {
      if (result.has(child)) continue
      result.add(child)
      pending.push(child)
    }
  }
  return result
}

/** Only newly authored ink belongs to the page's clear-ink operation.
 * Replacements of imported annotations keep their native identity and remain.
 * Source: pdfs-ui 1.6.3 clear-active-page-ink (ul), USER_CREATED predicate. */
export function authoredPdfInkIds(page: PdfPage, native: readonly NativePdfAnnotation[]): readonly string[] {
  const imported = new Set(native.map(annotation => annotation.id))
  return (page.annotations ?? []).filter(annotation => annotation.kind === PdfAnnotationType.INK && !annotation.locked && annotation.visible !== false && !imported.has(annotation.id))
    .map(annotation => annotation.id)
}
