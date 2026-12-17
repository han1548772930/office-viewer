import { PdfAnnotationType, PdfFieldKind, PdfFieldValueKind, PdfObjectKind, isPdfFormKind, pdfValueKindByField } from './pdf-kinds.ts'
import { preparedPdfSignature, type PreparedPdfSignature } from './pdf-certificate-signing.ts'
import { isPdfLinkQuad, type PdfLinkQuad } from './pdf-link-model.ts'
import {
  createWasmTaskControl, isWasmErrorData, isWasmRecord, isWasmTaskMetrics, matchesWasmTaskControl, WasmProtocolError,
} from '../../platform/wasm/task-protocol.ts'
import type { WasmTaskBudget, WasmTaskMetrics } from '../../platform/wasm/task-protocol.ts'
import type { PdfPage, PdfTextEdit } from './pdf-page-plan.ts'
import { annotationCost, MAX_PAGE_ANNOTATION_EDITS, MAX_PDF_ANNOTATION_EDITS, MAX_PDF_ANNOTATION_POINTS,
  MAX_PDF_ANNOTATION_TEXT, normalizeAnnotation, validAnnotationId } from './pdf-annotation-model.ts'
import type { NativePdfAnnotation, NativePdfAnnotationEdit, PdfAnnotationInput } from './pdf-annotation-model.ts'
import { normalizePdfFormValue, validPdfFieldId } from './pdf-form-model.ts'
import type { NativePdfFormDesign, NativePdfFormField, PdfFormValue, PdfFormValueSpec } from './pdf-form-model.ts'
import { normalizeNativePdfFormSubmission, type NativePdfFormSubmission } from './pdf-form-submission.ts'
import { contentObjectId, MAX_PAGE_CONTENT_OBJECTS, MAX_PDF_CONTENT_OBJECTS, MAX_PDF_CONTENT_TEXT, normalizeContentObject } from './pdf-content-object-model.ts'
import { MAX_PDF_TEXT_REPLACEMENT_TARGETS, type PdfObjectReplacementTarget } from './pdf-content-replacement.ts'
import { normalizeCellStyle, pdfStructuredBytes, type PdfTableCellStyle } from './pdf-structured-content.ts'
import type { NativePdfContentObject, PdfContentImageAsset, PdfContentImageFormat, PdfContentObject, PdfContentObjectInput } from './pdf-content-object-model.ts'
import { PDF_IMAGE_MAX_SIDE } from './pdf-image-bytes.ts'
import type { PdfAnnotationBounds } from './pdf-annotation-model.ts'
import type { NativePdfOutlineEdit } from './pdf-outline-model.ts'
import { normalizePdfDestination, type PdfDestination } from './pdf-destination.ts'
import type { NativePdfDownload } from './pdf-download-model.ts'
import type { NativePdfOcrPage } from './pdf-ocr-model.ts'

import { isPdfNativeSignatureReports, type PdfNativeSignatureReport } from './pdf-signature-verification.ts'
export type { PdfNativeSignatureReport } from './pdf-signature-verification.ts'

export type PdfGeometry = Pick<PdfPage, 'width' | 'height' | 'rotation' | 'elementStack'>
type PdfRenderPage = Pick<PdfPage, 'sourceIndex' | 'width' | 'height' | 'rotation'>
export interface NativePdfWritePage extends PdfRenderPage {
  blankFrameSourceIndex?: number
  links?: readonly { id: string; bounds: readonly number[]; replaceOrdinal?: number; translation?: readonly [number, number];
    target: { kind: 'original' } | { kind: 'page'; pageIndex: number; destination?: PdfDestination }
      | { kind: 'uri'; url: string } | Extract<NativePdfLinkTarget, { kind: 'named' }> }[]
  removeLinkOrdinals?: readonly number[]
  annotations?: readonly NativePdfAnnotationEdit[]
  removeAnnotationOrdinals?: readonly number[]
  annotationOrder?: readonly string[]
  readonly elementStack?: string
  textEdits?: readonly PdfTextEdit[]
  textEditsBeforeObjects?: number
  formValues?: readonly PdfFormValueSpec[]
  contentObjects?: readonly PdfContentObject[]
  sourceContentObjectIds?: readonly string[]
}
export interface PdfDocumentInformation {
  readonly version: string
  readonly byteLength: number
  readonly title: string | null
  readonly subject: string | null
  readonly author: string | null
  readonly keywords: string | null
  readonly creator: string | null
  readonly producer: string | null
  readonly creationDate: string | null
  readonly modificationDate: string | null
  readonly tagged: boolean
  readonly fastWebView: boolean
  readonly signed: boolean
  readonly permissions: PdfFilePermissions | null
  readonly readerPermissions?: Readonly<Required<PdfFilePermissionSettings>> | null
  readonly pageLabels?: readonly string[]
  readonly ocrPages?: readonly number[]
  readonly nativeContentImportIncomplete?: boolean
  /** Native opaque image and rectangle edge candidates in unrotated CropBox fractions. */
  readonly nativePaintEdges?: readonly (PdfPaintedBounds | null | undefined)[]
}
export interface PdfFilePermissions {
  readonly owner: boolean
  readonly modify: boolean
  readonly assemble: boolean
  readonly annotate: boolean
  readonly fill: boolean
  readonly copy: boolean
  readonly print: boolean
  readonly highQualityPrint: boolean
}
export type PdfFilePermissionSettings = { -readonly [Key in Exclude<keyof PdfFilePermissions, 'owner'>]?: boolean }
export interface NativePdfRedactionPage {
  /** Requires edit and annotate. Only supported standalone annotations inside a single area mark are removed. */
  readonly removeCoveredAnnotations?: boolean
  readonly removeIntersectingObjects?: boolean
  readonly sourceIndex: number
  readonly rotation: PdfPage['rotation']
  readonly regions: readonly (PdfSearchRectangle & { readonly fill?: readonly [number, number, number]; readonly textSelection?: boolean })[]
}
export interface PdfOutlineEntry {
  readonly navigation?: 'first' | 'last' | 'previous' | 'next'
  readonly id: string
  readonly parentId: string | null
  readonly title: string
  readonly pageId: string | null
  readonly expanded: boolean
  readonly destination?: PdfDestination
}
export interface NativePdfOutlineEntry extends Omit<PdfOutlineEntry, 'pageId'> {
  readonly sourceIndex: number | null
}
export type NativePdfLinkTarget =
  | { kind: 'page'; sourceIndex: number; destination?: PdfDestination }
  | { kind: 'named'; name: 'first' | 'last' | 'next' | 'previous' }
  | { kind: 'uri'; url: string; baseUrl: string | null }
export interface NativePdfLink {
  id: string
  sourceIndex: number
  ordinal: number
  bounds: [number, number, number, number]
  unclippedBounds?: [number, number, number, number]
  quads?: PdfLinkQuad[]
  target: NativePdfLinkTarget
}
export interface PdfInspection {
  pages: PdfGeometry[]
  information: PdfDocumentInformation
  outline: NativePdfOutlineEntry[]
  links: NativePdfLink[]
  annotations: NativePdfAnnotation[]
  fields: NativePdfFormField[]
  formSubmission?: NativePdfFormSubmission
  contentObjects: NativePdfContentObject[]
}
export interface PdfSearchRectangle { readonly x: number; readonly y: number; readonly width: number; readonly height: number }
export interface PdfSearchMatch { readonly pageId: string; readonly text: string; readonly rectangles: readonly PdfSearchRectangle[] }
export interface PdfSearchOutcome { readonly matches: readonly PdfSearchMatch[]; readonly truncated: boolean }
interface NativeSearchMatch { sourceIndex: number; text: string; rectangles: PdfSearchRectangle[] }
interface NativeSearchResult { matches: NativeSearchMatch[]; truncated: boolean }
export interface PdfTextGlyph { readonly start: number; readonly end: number; readonly rectangle: PdfSearchRectangle }
export interface PdfTextSpan {
  readonly id: string
  readonly text: string
  readonly separatorBefore: '' | ' ' | '\n'
  readonly fontName: string
  readonly fontSize: number
  readonly bold: boolean
  readonly italic: boolean
  readonly rectangle: PdfSearchRectangle
  readonly glyphs: readonly PdfTextGlyph[]
}
export type PdfPaintedBounds = readonly [number, number, number, number]
export interface PdfRenderedPage { width: number; height: number; pixels: Uint8Array<ArrayBuffer> }
/** Original UTF-16 scalar and its visible geometry in normalized author coordinates. */
export interface PdfContentTextGlyphLayout {
  readonly start: number
  readonly end: number
  /** Zero-based row (horizontal text) or column (vertical text) within the record. */
  readonly line: number
  readonly displayText: string
  readonly origin: readonly [number, number]
  readonly bounds: readonly [number, number, number, number]
  /** Caret segments retain unclipped coordinates, including RTL leading edges. */
  readonly leading: readonly [number, number, number, number]
  readonly trailing: readonly [number, number, number, number]
}
/** Native insertion position for an empty line or a non-drawing character. */
export interface PdfContentTextCaretLayout {
  readonly offset: number
  readonly line: number
  readonly bounds: readonly [number, number, number, number]
}
/** A visible fragment from the native writer's run layout, in author coordinates. */
export interface PdfContentTextRunLayout {
  readonly start: number
  readonly end: number
  readonly text: string
  readonly bounds: readonly [number, number, number, number]
  readonly fontName: string
  readonly fontSize: number
  /** Resolved percentage; absent in earlier public layout fixtures means 100. */
  readonly horizontalScale?: number
  /** Resolved physical PDF points; origins already include the resulting advance. */
  readonly charSpacing?: number
  readonly bold: boolean
  readonly italic: boolean
  readonly underline: boolean
  readonly strikeout: boolean
  readonly textColor: readonly [number, number, number]
  /** Glyph origins already include the native baseline displacement. */
  readonly baseline?: 'normal' | 'subscript' | 'superscript'
  readonly textBackgroundColor?: readonly [number, number, number]
  readonly glyphs?: readonly PdfContentTextGlyphLayout[]
}
/** Marker commands from the native layout; they never participate in text selection offsets. */
export type PdfContentMarkerLayout = {
  readonly kind: 'text'; readonly text: string; readonly origin: readonly [number, number]
  readonly fontName: string; readonly fontSize: number; readonly bold: boolean; readonly italic: boolean
  readonly horizontalScale?: number
  readonly color: readonly [number, number, number]
} | {
  readonly kind: 'polygon'; readonly points: readonly (readonly [number, number])[]; readonly closed: boolean
  readonly fill: readonly [number, number, number] | null; readonly stroke: readonly [number, number, number] | null
  readonly lineWidth: number
}
export interface PdfContentRecordLayout {
  readonly id: string
  readonly bounds: readonly [number, number, number, number]
  /** Backing area containing the native text region and its reserved marker slot. */
  readonly editorBounds?: readonly [number, number, number, number]
  readonly markers?: readonly PdfContentMarkerLayout[]
  /** Author-oriented normalized text area, including native padding/alignment. */
  readonly textBounds?: readonly [number, number, number, number]
  readonly textColor?: readonly [number, number, number]
  readonly fill?: readonly [number, number, number] | null
  /** Resolved anchor appearance in physical points, including inherited properties. */
  readonly cellStyle?: PdfTableCellStyle
  readonly textRuns?: readonly PdfContentTextRunLayout[]
  readonly textCarets?: readonly PdfContentTextCaretLayout[]
}
/** Native paragraph preview in physical points, with records relative to its applied height. */
export interface NativePdfContentAutoFitLayout {
  readonly records: readonly PdfContentRecordLayout[]
  readonly requiredHeight: number
  readonly appliedHeight: number
  readonly overflow: boolean
}
interface NativePdfMergeResult { bytes: Uint8Array<ArrayBuffer>; warnings: readonly string[] }
interface NativePdfImageInfo { width: number; height: number }
export interface NativePdfObjectImage { format: PdfContentImageFormat; bytes: ArrayBuffer }
export type NativePdfPageFrameEdit =
  | { type: 'crop'; pageIndex: number; bounds: PdfAnnotationBounds }
  | { type: 'resize'; pageIndex: number; width: number; height: number }
export type PdfMetadataPatch = Partial<Readonly<Record<'title' | 'subject' | 'author' | 'keywords', string | null>>>
interface PdfNativeTextReplacement {
  count: number
  objects: { id: string; text: string; count: number; edits?: readonly { start: number; end: number; text: string; joinId?: number }[] }[]
  sourceContentObjects?: readonly NativePdfContentObject[]
}
export type NativePdfRequest = (
  | { type: 'contentLayout'; source: null; input: { object: PdfContentObject; width: number; height: number } }
  | { type: 'contentAutoFitLayout'; source: null; input: { object: PdfContentObject; width: number; height: number;
    autoFit: { maximumHeight: number; zoom: number } } }
  | { type: 'inspect'; source: Blob }
  | { type: 'signatures'; source: Blob; authorityPins?: readonly string[]; supplemental?: Blob }
  | { type: 'inspectImage'; source: Blob; format: PdfContentImageFormat }
  | { type: 'readObjectImage'; source: Blob; sourceIndex: number; objectId: string }
  | { type: 'write'; source: Blob | null; plan: readonly NativePdfWritePage[]; extraction?: boolean }
  | { type: 'prepareSignature'; source: Blob | null; plan: readonly NativePdfWritePage[] }
  | { type: 'sanitize'; source: Blob | null; plan: readonly NativePdfWritePage[];
    flags: { metadata: boolean; annotations: boolean; attachments: boolean; forms: boolean; croppedContent?: boolean; croppedImagePixels?: boolean; nativeCroppedImagePixels?: boolean; hiddenLayers?: boolean } }
  | { type: 'frame'; source: Blob | null; plan: readonly NativePdfWritePage[]; edit: NativePdfPageFrameEdit }
  | { type: 'metadata'; source: Blob | null; plan: readonly NativePdfWritePage[]; patch: PdfMetadataPatch }
  | { type: 'formDesign'; source: Blob | null; plan: readonly NativePdfWritePage[]; design: NativePdfFormDesign }
  | { type: 'outline'; source: Blob | null; plan: readonly NativePdfWritePage[]; edits: readonly NativePdfOutlineEdit[] }
  | { type: 'redact'; source: Blob | null; plan: readonly NativePdfWritePage[]; pages: readonly NativePdfRedactionPage[] }
  | { type: 'ocr'; source: Blob | null; plan: readonly NativePdfWritePage[]; pages: readonly NativePdfOcrPage[] }
  | { type: 'protection'; source: Blob | null; plan: readonly NativePdfWritePage[]; remove: boolean;
    permissions: PdfFilePermissionSettings; openingCredential?: Uint8Array<ArrayBuffer>; ownerCredential?: Uint8Array<ArrayBuffer> }
  | { type: 'download'; source: Blob | null; plan: readonly NativePdfWritePage[]; output: NativePdfDownload }
  | { type: 'merge'; source: Blob | null; plan: readonly NativePdfWritePage[]; additions: readonly Blob[]; index: number }
  | { type: 'copyPage'; source: Blob | null; plan: readonly NativePdfWritePage[]; index: number }
  | { type: 'render'; source: Blob | null; input: { page: NativePdfWritePage; dpi: number; includeAnnotations: boolean; boundsOnly?: boolean; nativePaintEdges?: PdfPaintedBounds } }
  | { type: 'search'; source: Blob | null; input: {
    query: string; matchCase: boolean; wholeWord: boolean; pages: readonly { sourceIndex: number; rotation: PdfPage['rotation'] }[]
    plan?: readonly NativePdfWritePage[]
  } }
  | { type: 'text'; source: Blob | null; page: { sourceIndex: number; rotation: PdfPage['rotation']; plan?: readonly NativePdfWritePage[] } }
  | { type: 'replace'; source: Blob | null; pages: readonly { sourceIndex: number | null; edits: readonly PdfTextEdit[];
    objects?: readonly PdfObjectReplacementTarget[]; sourceContentObjectIds?: readonly string[]; protectedSourceIds?: readonly string[];
    textEditsBeforeObjects?: number; includeSourceContentObjects?: boolean }[] }
) & { images?: readonly PdfContentImageAsset[]; sourcePassword?: Uint8Array<ArrayBuffer> }

export interface NativePdfTaskOptions {
  signal?: AbortSignal
  budget?: Partial<WasmTaskBudget>
  onMetrics?(metrics: WasmTaskMetrics): void
}

const nativeModule = () => new URL(import.meta.env.BASE_URL + 'wasm-pdf/office_pdf.js', globalThis.location?.href ?? import.meta.url).href
let taskSequence = 0

// One idle transport across PDFs. Factories are owned by the document facade;
// unmarked/custom callers retain the existing one-task transport contract.
const reusableFactories = new WeakSet<() => Worker>()
const retainedSourceKeys = new WeakMap<Blob, string>()
let idleWorker: { factory: () => Worker; worker: Worker; unitId: string; moduleUrl: string; timer: ReturnType<typeof setTimeout> } | undefined

export function createNativePdfWorkerFactory(factory: () => Worker): () => Worker {
  reusableFactories.add(factory)
  return factory
}

function clearIdleWorker(): void {
  const idle = idleWorker
  idleWorker = undefined
  if (!idle) return
  clearTimeout(idle.timer)
  idle.worker.onmessage = idle.worker.onerror = idle.worker.onmessageerror = null
  idle.worker.terminate()
}

export function disposeNativePdfWorkerFactory(factory: () => Worker): void {
  reusableFactories.delete(factory)
  if (idleWorker?.factory === factory) clearIdleWorker()
}

function acquireNativeWorker(factory: () => Worker, unitId: string, moduleUrl: string): Worker {
  const idle = idleWorker
  if (idle && idle.factory === factory && idle.unitId === unitId && idle.moduleUrl === moduleUrl && reusableFactories.has(factory)) {
    idleWorker = undefined
    clearTimeout(idle.timer)
    idle.worker.onmessage = idle.worker.onerror = idle.worker.onmessageerror = null
    return idle.worker
  }
  clearIdleWorker()
  return factory()
}

function retainNativeWorker(factory: () => Worker, worker: Worker, unitId: string, moduleUrl: string): void {
  clearIdleWorker()
  const discard = () => { if (idleWorker?.worker === worker) clearIdleWorker() }
  worker.onerror = discard
  worker.onmessageerror = discard
  idleWorker = { factory, worker, unitId, moduleUrl, timer: setTimeout(discard, 30_000) }
}

function pageGeometry(value: unknown): value is PdfGeometry {
  return isWasmRecord(value) && typeof value.width === 'number' && Number.isFinite(value.width) && value.width > 0
    && typeof value.height === 'number' && Number.isFinite(value.height) && value.height > 0
    && (value.elementStack === undefined || typeof value.elementStack === 'string' && /^[AC]{2,1536}$/.test(value.elementStack) && value.elementStack.includes('AC'))
    && [0, 90, 180, 270].some(rotation => rotation === value.rotation)
}

function pageLabels(value: unknown, pageCount: number): boolean {
  if (value === undefined) return true
  if (!Array.isArray(value) || value.length !== pageCount) return false
  const encoder = new TextEncoder()
  let total = 0
  return value.every(label => {
    if (typeof label !== 'string' || label.length > 1024) return false
    const bytes = encoder.encode(label).length
    total += bytes
    return bytes <= 1024 && total <= 1024 * 1024
  })
}

function documentInformation(value: unknown, pageCount: number): value is PdfDocumentInformation {
  return isWasmRecord(value) && typeof value.version === 'string' && /^[0-9]+\.[0-9]+$/.test(value.version)
    && typeof value.byteLength === 'number' && Number.isSafeInteger(value.byteLength) && value.byteLength > 0
    && typeof value.tagged === 'boolean' && typeof value.fastWebView === 'boolean' && typeof value.signed === 'boolean'
    && (value.permissions === null || hasFilePermissions(value.permissions))
    && (value.readerPermissions == null || hasReaderPermissions(value.readerPermissions))
    && (value.nativeContentImportIncomplete === undefined || typeof value.nativeContentImportIncomplete === 'boolean')
    && (value.nativePaintEdges === undefined || Array.isArray(value.nativePaintEdges)
      && value.nativePaintEdges.length === pageCount && Array.from(value.nativePaintEdges).every(edge => edge == null
        || Array.isArray(edge) && edge.length === 4 && Array.from(edge).every(v => typeof v === 'number' && Number.isFinite(v) && v >= 0 && v <= 1)
          && edge[0] < edge[2] && edge[1] < edge[3]))
    && pageLabels(value.pageLabels, pageCount)
    && (value.ocrPages === undefined || Array.isArray(value.ocrPages) && value.ocrPages.length <= pageCount
      && Array.from(value.ocrPages).every((index, order, indices) => Number.isSafeInteger(index) && index >= 0 && index < pageCount
        && (order === 0 || index > indices[order - 1])))
    && ['title', 'subject', 'author', 'keywords', 'creator', 'producer', 'creationDate', 'modificationDate'].every(key =>
      value[key] === null || typeof value[key] === 'string' && value[key].length <= 65_536)
}
function hasFilePermissions(value: unknown): value is PdfFilePermissions {
  return hasReaderPermissions(value) && 'owner' in value && typeof value.owner === 'boolean'
}
function hasReaderPermissions(value: unknown): value is Required<PdfFilePermissionSettings> {
  return isWasmRecord(value) && ['modify', 'assemble', 'annotate', 'fill', 'copy', 'print', 'highQualityPrint'].every(key => typeof value[key] === 'boolean')
}

function nativeOutline(value: unknown, pageCount: number): value is NativePdfOutlineEntry[] {
  if (!Array.isArray(value) || value.length > 16_000) return false
  const seen = new Set<string>()
  return value.every(entry => {
    if (!isWasmRecord(entry) || typeof entry.id !== 'string' || !entry.id || entry.id.length > 256 || seen.has(entry.id)
      || (entry.parentId !== null && (typeof entry.parentId !== 'string' || !seen.has(entry.parentId)))
      || typeof entry.title !== 'string' || entry.title.length > 16_384 || typeof entry.expanded !== 'boolean'
      || (entry.sourceIndex !== null && (typeof entry.sourceIndex !== 'number' || !Number.isSafeInteger(entry.sourceIndex)
        || entry.sourceIndex < 0 || entry.sourceIndex >= pageCount))) return false
    if (entry.navigation !== undefined && (entry.sourceIndex !== null || entry.destination !== undefined
      || typeof entry.navigation !== 'string' || !['first', 'last', 'previous', 'next'].includes(entry.navigation))) return false
    if (entry.destination !== undefined) {
      if (entry.sourceIndex === null) return false
      try { normalizePdfDestination(entry.destination) } catch { return false }
    }
    seen.add(entry.id)
    return true
  })
}

function nativeLinks(value: unknown, pageCount: number): value is NativePdfLink[] {
  if (!Array.isArray(value) || value.length > 16_000) return false
  const isIndex = (index: unknown) => typeof index === 'number' && Number.isSafeInteger(index) && index >= 0 && index < pageCount
  const validText = (text: unknown) => typeof text === 'string' && text.length > 0 && text.length <= 16384
  const seen = new Set<string>()
  let quadCount = 0
  return value.every(link => {
    if (!isWasmRecord(link) || typeof link.id !== 'string' || !link.id || link.id.length > 256 || seen.has(link.id)
      || !isIndex(link.sourceIndex) || typeof link.ordinal !== 'number' || !Number.isSafeInteger(link.ordinal)
      || link.ordinal < 0 || !Array.isArray(link.bounds) || link.bounds.length !== 4
      || !link.bounds.every(value => typeof value === 'number' && value >= 0 && value <= 1)
      || !(link.bounds[0] < link.bounds[2] && link.bounds[1] < link.bounds[3]) || !isWasmRecord(link.target)) return false
    const clipped = link.bounds, full = link.unclippedBounds
    if (full !== undefined && (!Array.isArray(full) || full.length !== 4 || !full.every((v, index) =>
      Number.isFinite(v) && Math.max(0, Math.min(1, v)) === clipped[index]))) return false
    if (link.quads !== undefined && (!Array.isArray(link.quads) || !link.quads.length
      || (quadCount += link.quads.length) > 32_768
      || !link.quads.every(isPdfLinkQuad))) return false
    const target = link.target
    seen.add(link.id)
    if (target.kind === 'page') {
      if (!isIndex(target.sourceIndex)) return false
      try { if (target.destination !== undefined) normalizePdfDestination(target.destination) } catch { return false }
      return true
    }
    if (target.kind === 'named') return ['first', 'last', 'next', 'previous'].some(name => name === target.name)
    return target.kind === 'uri' && validText(target.url) && (target.baseUrl === null || validText(target.baseUrl))
  })
}

function nativeAnnotations(value: unknown, pageCount: number): value is NativePdfAnnotation[] {
  if (!Array.isArray(value) || value.length > MAX_PDF_ANNOTATION_EDITS) return false
  const ids = new Set<string>(), ordinals = new Set<string>(), counts = new Map<number, number>()
  let points = 0, text = 0
  return value.every(annotation => {
    if (!isWasmRecord(annotation) || !validAnnotationId(annotation.id)
      || typeof annotation.sourceIndex !== 'number' || !Number.isSafeInteger(annotation.sourceIndex)
      || annotation.sourceIndex < 0 || annotation.sourceIndex >= pageCount || typeof annotation.ordinal !== 'number'
      || !Number.isSafeInteger(annotation.ordinal) || annotation.ordinal < 0
      || ![0, 90, 180, 270].some(rotation => rotation === annotation.rotation)
      || annotation.parentOrdinal != null && (typeof annotation.parentOrdinal !== 'number'
        || !Number.isSafeInteger(annotation.parentOrdinal) || annotation.parentOrdinal < 0 || annotation.parentOrdinal === annotation.ordinal)
      || typeof annotation.content !== 'string' || typeof annotation.author !== 'string'
      || annotation.readOnly !== undefined && typeof annotation.readOnly !== 'boolean'
      || annotation.noteTransformable !== undefined && (annotation.kind !== PdfAnnotationType.TEXT || annotation.noteTransformable !== false)
      || annotation.stampTransformable !== undefined && (annotation.kind !== PdfAnnotationType.STAMP || annotation.stampTransformable !== false)
      || annotation.resolved !== undefined && typeof annotation.resolved !== 'boolean'
      || !Array.isArray(annotation.color) || !Array.isArray(annotation.quads) || !Array.isArray(annotation.strokes)
      || typeof annotation.opacity !== 'number' || typeof annotation.lineWidth !== 'number') return false
    const key = `${annotation.sourceIndex}:${annotation.id}`, slot = `${annotation.sourceIndex}:${annotation.ordinal}`
    if (ids.has(key) || ordinals.has(slot)) return false
    ids.add(key)
    ordinals.add(slot)
    const count = (counts.get(annotation.sourceIndex) ?? 0) + 1
    counts.set(annotation.sourceIndex, count)
    try {
      const input = normalizeAnnotation(annotation as unknown as PdfAnnotationInput)
      const cost = annotationCost({ ...input, id: annotation.id })
      points += cost.points
      text += cost.text
      return count <= MAX_PAGE_ANNOTATION_EDITS && points <= MAX_PDF_ANNOTATION_POINTS && text <= MAX_PDF_ANNOTATION_TEXT
    } catch { return false }
  })
}

function nativeFormFields(value: unknown, pageCount: number): value is NativePdfFormField[] {
  if (!Array.isArray(value) || value.length > 16_000) return false
  const ids = new Set<string>(), counts = new Map<number, number>()
  const ranks = new Set<number>()
  const tabOrders = new Map<number, unknown>()
  let bytes = 0
  const encoder = new TextEncoder()
  const charge = (input: unknown, limit: number) => {
    if (typeof input !== 'string' || input.length > limit) return false
    const size = encoder.encode(input).length
    bytes += size
    return size <= limit && bytes <= 4 * 1024 * 1024
  }
  return value.every(field => {
    if (!isWasmRecord(field) || !validPdfFieldId(field.id) || ids.has(field.id)
      || field.designId !== null && !contentObjectId(field.designId)
      || !validPdfFieldId(field.fieldId) || typeof field.sourceIndex !== 'number'
      || !Number.isSafeInteger(field.sourceIndex) || field.sourceIndex < 0 || field.sourceIndex >= pageCount
      || field.structureOrder !== undefined && (typeof field.structureOrder !== 'number' || !Number.isSafeInteger(field.structureOrder) || field.structureOrder < 0 || field.structureOrder >= value.length || ranks.has(field.structureOrder))
      || field.tabOrder !== undefined && (field.structureOrder !== undefined
        || !['row', 'row-right-to-left', 'column', 'column-right-to-left'].some(order => order === field.tabOrder))
      || typeof field.ordinal !== 'number' || !Number.isSafeInteger(field.ordinal) || field.ordinal < 0
      || ![0, 90, 180, 270].some(rotation => rotation === field.rotation)
      || field.widgetRotation !== undefined && ![0, 90, 180, 270].some(rotation => rotation === field.widgetRotation)
      || field.quadding !== undefined && ![0, 1, 2].some(q => q === field.quadding)
      || !isPdfFormKind(field.kind)
      || !Array.isArray(field.bounds) || field.bounds.length !== 4 || !field.bounds.every(point =>
        typeof point === 'number' && point >= 0 && point <= 1)
      || !(field.bounds[0] < field.bounds[2] && field.bounds[1] < field.bounds[3])
      || !charge(field.name, 1024) || !charge(field.label, 1024)
      || field.mappingName !== undefined && !charge(field.mappingName, 1024)
      || !['readOnly', 'required', 'multiline', 'password', 'editable', 'multiSelect', 'noToggleToOff'].every(key => typeof field[key] === 'boolean')
      || field.comb !== undefined && typeof field.comb !== 'boolean'
      || field.topIndex !== undefined && (field.kind !== PdfFieldKind.LIST || !Array.isArray(field.options)
        || typeof field.topIndex !== 'number' || !Number.isSafeInteger(field.topIndex)
        || field.topIndex < 0 || field.topIndex >= field.options.length)
      || field.sortOptions !== undefined && (typeof field.sortOptions !== 'boolean'
        || field.sortOptions && pdfValueKindByField[field.kind] !== PdfFieldValueKind.CHOICE)
      || field.commitOnSelection !== undefined && (typeof field.commitOnSelection !== 'boolean'
        || field.commitOnSelection && pdfValueKindByField[field.kind] !== PdfFieldValueKind.CHOICE)
      || field.doNotSpellCheck !== undefined && typeof field.doNotSpellCheck !== 'boolean'
      || field.doNotScroll !== undefined && (typeof field.doNotScroll !== 'boolean' || field.doNotScroll && field.kind !== PdfFieldKind.TEXT)
      || field.radiosInUnison !== undefined && typeof field.radiosInUnison !== 'boolean'
      || field.noExport !== undefined && typeof field.noExport !== 'boolean'
      || field.maxLength !== null && (typeof field.maxLength !== 'number' || !Number.isSafeInteger(field.maxLength) || field.maxLength < 0)
      || field.onValue !== null && !charge(field.onValue, 1024)
      || field.exportValue !== undefined && field.exportValue !== null && !charge(field.exportValue, 65_536)
      || !Array.isArray(field.options) || field.options.length > 1024
      || !field.options.every(option => isWasmRecord(option) && charge(option.value, 65_536) && charge(option.label, 65_536))) return false
    if (tabOrders.has(field.sourceIndex) && tabOrders.get(field.sourceIndex) !== field.tabOrder) return false
    tabOrders.set(field.sourceIndex, field.tabOrder)
    if (typeof field.structureOrder === 'number') ranks.add(field.structureOrder)
    ids.add(field.id)
    const count = (counts.get(field.sourceIndex) ?? 0) + 1
    counts.set(field.sourceIndex, count)
    try {
      const expected = pdfValueKindByField[field.kind]
      const current = normalizePdfFormValue(field.value as PdfFormValue)
      const initial = field.defaultValue === null ? null : normalizePdfFormValue(field.defaultValue as PdfFormValue)
      return count <= 1024 && current.kind === expected && (!initial || initial.kind === expected)
        && charge(JSON.stringify(current), 1024 * 1024) && (!initial || charge(JSON.stringify(initial), 1024 * 1024))
    } catch { return false }
  })
}

function nativeContentObjects(value: unknown, pageCount: number): value is NativePdfContentObject[] {
  if (!Array.isArray(value) || value.length > MAX_PDF_CONTENT_OBJECTS) return false
  const ids = new Set<string>(), counts = new Map<number, number>()
  const encoder = new TextEncoder()
  let bytes = 0
  return value.every(object => {
    if (!isWasmRecord(object) || !contentObjectId(object.id) || typeof object.sourceIndex !== 'number'
      || !Number.isSafeInteger(object.sourceIndex) || object.sourceIndex < 0 || object.sourceIndex >= pageCount
      || ![0, 90, 180, 270].some(rotation => rotation === object.rotation)
      || object.basisRotation != null && ![0, 90, 180, 270].some(rotation => rotation === object.basisRotation)
      || typeof object.text !== 'string' || typeof object.fontName !== 'string') return false
    const key = `${object.sourceIndex}:${object.id}`
    if (ids.has(key)) return false
    ids.add(key)
    const count = (counts.get(object.sourceIndex) ?? 0) + 1
    counts.set(object.sourceIndex, count)
    try {
      const normalized = normalizeContentObject(object as unknown as PdfContentObjectInput)
      if (normalized.nativeMetrics) bytes += encoder.encode(normalized.nativeMetrics.fontName).length + normalized.nativeMetrics.widths.length * 16
      bytes += encoder.encode(object.id).length + encoder.encode(object.text).length + encoder.encode(object.fontName).length
      if (normalized.body) bytes += pdfStructuredBytes(normalized.body)
      if (normalized.wordArt) bytes += encoder.encode(JSON.stringify(normalized.wordArt)).length
      if (normalized.chart) bytes += encoder.encode(JSON.stringify(normalized.chart)).length
      return count <= MAX_PAGE_CONTENT_OBJECTS && bytes <= MAX_PDF_CONTENT_TEXT
    } catch { return false }
  })
}

function searchRectangle(value: unknown): value is PdfSearchRectangle {
  if (!isWasmRecord(value)) return false
  const { x, y, width, height } = value
  return typeof x === 'number' && typeof y === 'number' && typeof width === 'number' && typeof height === 'number'
    && x >= 0 && y >= 0 && width > 0 && height > 0 && x + width <= 1.00000000001 && y + height <= 1.00000000001
}

function searchResult(value: unknown, indices: ReadonlySet<number>): value is NativeSearchResult {
  return isWasmRecord(value) && typeof value.truncated === 'boolean' && Array.isArray(value.matches)
    && value.matches.length <= 2000 && value.matches.every(match =>
      isWasmRecord(match) && typeof match.sourceIndex === 'number' && indices.has(match.sourceIndex)
      && typeof match.text === 'string' && match.text.length > 0 && match.text.length <= 2048
      && Array.isArray(match.rectangles) && match.rectangles.length > 0 && match.rectangles.length <= 1024
      && match.rectangles.every(searchRectangle))
}

function textSpans(value: unknown): value is PdfTextSpan[] {
  if (!Array.isArray(value) || value.length > 32_768) return false
  const ids = new Set<string>()
  let glyphsCount = 0, textLength = 0
  return value.every(span => {
    if (!isWasmRecord(span) || typeof span.id !== 'string' || span.id.length > 256 || !span.id || ids.has(span.id)
      || typeof span.text !== 'string' || typeof span.fontName !== 'string' || span.fontName.length > 4096
      || (span.separatorBefore !== '' && span.separatorBefore !== ' ' && span.separatorBefore !== '\n')
      || typeof span.fontSize !== 'number' || !Number.isFinite(span.fontSize) || span.fontSize < 0
      || typeof span.bold !== 'boolean' || typeof span.italic !== 'boolean'
      || !searchRectangle(span.rectangle) || !Array.isArray(span.glyphs)) return false
    glyphsCount += span.glyphs.length
    textLength += span.text.length
    if (glyphsCount > 65_536 || textLength > 4_194_304) return false
    ids.add(span.id)
    const length = span.text.length
    let previous = 0
    return span.glyphs.every(glyph => {
      if (!isWasmRecord(glyph) || typeof glyph.start !== 'number' || !Number.isSafeInteger(glyph.start)
        || typeof glyph.end !== 'number' || !Number.isSafeInteger(glyph.end) || !(glyph.start >= previous
          && glyph.end > glyph.start && glyph.end <= length) || !searchRectangle(glyph.rectangle)) return false
      previous = glyph.end
      return true
    })
  })
}

export function runNativePdf(
  createWorker: () => Worker, unitId: string, baseRevision: number,
  request: Extract<NativePdfRequest, { type: 'contentLayout' }>, options: NativePdfTaskOptions,
): Promise<readonly PdfContentRecordLayout[]>
export function runNativePdf(
  createWorker: () => Worker, unitId: string, baseRevision: number,
  request: Extract<NativePdfRequest, { type: 'contentAutoFitLayout' }>, options: NativePdfTaskOptions,
): Promise<NativePdfContentAutoFitLayout>
export function runNativePdf(
  createWorker: () => Worker, unitId: string, baseRevision: number,
  request: Extract<NativePdfRequest, { type: 'inspect' }>, options: NativePdfTaskOptions,
): Promise<PdfInspection>
export function runNativePdf(
  createWorker: () => Worker, unitId: string, baseRevision: number,
  request: Extract<NativePdfRequest, { type: 'signatures' }>, options: NativePdfTaskOptions,
): Promise<readonly PdfNativeSignatureReport[]>
export function runNativePdf(
  createWorker: () => Worker, unitId: string, baseRevision: number,
  request: Extract<NativePdfRequest, { type: 'prepareSignature' }>, options: NativePdfTaskOptions,
): Promise<PreparedPdfSignature>
export function runNativePdf(
  createWorker: () => Worker, unitId: string, baseRevision: number,
  request: Extract<NativePdfRequest, { type: 'inspectImage' }>, options: NativePdfTaskOptions,
): Promise<NativePdfImageInfo>
export function runNativePdf(
  createWorker: () => Worker, unitId: string, baseRevision: number,
  request: Extract<NativePdfRequest, { type: 'readObjectImage' }>, options: NativePdfTaskOptions,
): Promise<NativePdfObjectImage>
export function runNativePdf(
  createWorker: () => Worker, unitId: string, baseRevision: number,
  request: Extract<NativePdfRequest, { type: 'write' | 'sanitize' | 'frame' | 'metadata' | 'formDesign' | 'outline' | 'download' | 'redact' | 'ocr' | 'protection' }>, options: NativePdfTaskOptions,
): Promise<Uint8Array<ArrayBuffer>>
export function runNativePdf(
  createWorker: () => Worker, unitId: string, baseRevision: number,
  request: Extract<NativePdfRequest, { type: 'merge' | 'copyPage' }>, options: NativePdfTaskOptions,
): Promise<NativePdfMergeResult>
export function runNativePdf(
  createWorker: () => Worker, unitId: string, baseRevision: number,
  request: Extract<NativePdfRequest, { type: 'render' }> & { input: { boundsOnly: true } }, options: NativePdfTaskOptions,
): Promise<PdfPaintedBounds | null>
export function runNativePdf(
  createWorker: () => Worker, unitId: string, baseRevision: number,
  request: Extract<NativePdfRequest, { type: 'render' }> & { input: { boundsOnly?: false } }, options: NativePdfTaskOptions,
): Promise<PdfRenderedPage>
export function runNativePdf(
  createWorker: () => Worker, unitId: string, baseRevision: number,
  request: Extract<NativePdfRequest, { type: 'render' }>, options: NativePdfTaskOptions,
): Promise<PdfRenderedPage | PdfPaintedBounds | null>
export function runNativePdf(
  createWorker: () => Worker, unitId: string, baseRevision: number,
  request: Extract<NativePdfRequest, { type: 'search' }>, options: NativePdfTaskOptions,
): Promise<NativeSearchResult>
export function runNativePdf(
  createWorker: () => Worker, unitId: string, baseRevision: number,
  request: Extract<NativePdfRequest, { type: 'text' }>, options: NativePdfTaskOptions,
): Promise<PdfTextSpan[]>
export function runNativePdf(
  createWorker: () => Worker, unitId: string, baseRevision: number,
  request: Extract<NativePdfRequest, { type: 'replace' }>, options: NativePdfTaskOptions,
): Promise<PdfNativeTextReplacement[]>
export async function runNativePdf(
  createWorker: () => Worker,
  unitId: string,
  baseRevision: number,
  request: NativePdfRequest,
  options: NativePdfTaskOptions,
): Promise<NativePdfResult> {
  const release = await reservePdfWorker(options.signal)
  try { return await requestNativePdf(createWorker, unitId, baseRevision, request, options) }
  finally { release() }
}

type NativePdfResult = PreparedPdfSignature | PdfPaintedBounds | null | PdfInspection | NativePdfImageInfo | NativePdfObjectImage | Uint8Array<ArrayBuffer> | NativePdfMergeResult | PdfRenderedPage
  | NativeSearchResult | PdfTextSpan[] | PdfNativeTextReplacement[] | readonly PdfNativeSignatureReport[] | readonly PdfContentRecordLayout[] | NativePdfContentAutoFitLayout

function requestNativePdf(
  createWorker: () => Worker,
  unitId: string,
  baseRevision: number,
  request: NativePdfRequest,
  options: NativePdfTaskOptions,
): Promise<NativePdfResult> {
  options.signal?.throwIfAborted()
  if (request.type === 'copyPage' && (!Array.isArray(request.plan) || request.plan.length < 1 || request.plan.length >= 4000
    || !Number.isSafeInteger(request.index) || request.index < 0 || request.index >= request.plan.length)) {
    throw new WasmProtocolError('PDF_INVALID', 'Invalid PDF copy page.')
  }
  const context = createWasmTaskControl(request.type === 'inspect' || request.type === 'inspectImage' || request.type === 'readObjectImage' || request.type === 'signatures' ? 'parse'
    : ['write', 'merge', 'copyPage', 'prepareSignature', 'sanitize', 'frame', 'metadata', 'formDesign', 'outline', 'download', 'redact', 'ocr', 'protection'].includes(request.type) ? 'export'
    : request.type === 'search' || request.type === 'text' || request.type === 'replace' ? 'documentSearch' : 'layout',
    `pdf-${++taskSequence}`, unitId, baseRevision, options.budget)
  const sourceBytes = (request.source?.size ?? 0) + (request.type === 'signatures' ? request.supplemental?.size ?? 0 : 0)
    + (request.type === 'merge' ? request.additions.reduce((size, file) => size + file.size, 0) : 0)
    + (request.images?.reduce((size, asset) => size + asset.blob.size, 0) ?? 0)
  if (sourceBytes > Math.min(context.budget.maxInputBytes, context.budget.maxWorkingBytes / 6)) {
    throw new WasmProtocolError('WASM_MEMORY_LIMIT', 'PDF source exceeds the input budget.')
  }
  const moduleUrl = nativeModule()
  const worker = acquireNativeWorker(createWorker, unitId, moduleUrl)
  return new Promise((resolve, reject) => {
    let settled = false
    const finish = (operation: () => void, reusable = false) => {
      if (settled) return
      settled = true
      clearTimeout(timeout)
      options.signal?.removeEventListener('abort', abort)
      worker.onmessage = null
      worker.onerror = null
      worker.onmessageerror = null
      try {
        if (reusable && reusableFactories.has(createWorker)) retainNativeWorker(createWorker, worker, unitId, moduleUrl)
        else worker.terminate()
      } finally { operation() }
    }
    const fail = (error: unknown) => finish(() => reject(error))
    const abort = () => fail(options.signal?.reason ?? new DOMException('PDF task cancelled.', 'AbortError'))
    const timeout = setTimeout(() => fail(new WasmProtocolError('PDF_TIMEOUT', 'PDF task exceeded its deadline.')), 60_000)
    options.signal?.addEventListener('abort', abort, { once: true })
    worker.onerror = event => fail(new WasmProtocolError('PDF_WORKER_FAILED', 'PDF Worker failed.', event.message))
    worker.onmessageerror = () => fail(new WasmProtocolError('PDF_WORKER_FAILED', 'PDF result could not be transferred.'))
    worker.onmessage = ({ data }: MessageEvent<unknown>) => {
      if (settled) return
      try {
        if (!isWasmRecord(data) || !matchesWasmTaskControl(data.context, context)) {
          throw new WasmProtocolError('WASM_PROTOCOL_MISMATCH', 'PDF Worker returned a stale result.')
        }
        if (isWasmErrorData(data.error)) throw new WasmProtocolError(data.error.code, data.error.message, data.error.details ?? undefined)
        if (!isWasmTaskMetrics(data.metrics)) throw new WasmProtocolError('WASM_PROTOCOL_MISMATCH', 'Invalid PDF task metrics.')
        let result: NativePdfResult
        if (request.type === 'inspect') {
          if (!Array.isArray(data.pages) || !data.pages.length || data.pages.length > 4000 || !Array.from(data.pages).every(pageGeometry)
            || !documentInformation(data.information, data.pages.length) || data.information.byteLength !== request.source.size
            || !nativeOutline(data.outline, data.pages.length) || !nativeLinks(data.links, data.pages.length)
            || !nativeAnnotations(data.annotations, data.pages.length) || !nativeFormFields(data.fields, data.pages.length)
            || !nativeContentObjects(data.contentObjects, data.pages.length)) {
            throw new WasmProtocolError('PDF_INVALID', 'Invalid page information returned by the PDF reader.')
          }
          result = { pages: data.pages, information: data.information, outline: data.outline, links: data.links,
            annotations: data.annotations, fields: data.fields, formSubmission: normalizeNativePdfFormSubmission(data.formSubmission, data.pages.length),
            contentObjects: data.contentObjects }
        } else if (request.type === 'signatures') {
          if (!isPdfNativeSignatureReports(data.signatures, request.source.size)) {
            throw new WasmProtocolError('WASM_PROTOCOL_MISMATCH', 'Invalid PDF signature report.')
          }
          result = data.signatures
        } else if (request.type === 'inspectImage') {
          const { width, height } = data
          if (typeof width !== 'number' || !Number.isSafeInteger(width) || width < 1 || width > PDF_IMAGE_MAX_SIDE
            || typeof height !== 'number' || !Number.isSafeInteger(height) || height < 1 || height > PDF_IMAGE_MAX_SIDE || width * height > 8_000_000) {
            throw new WasmProtocolError('WASM_PROTOCOL_MISMATCH', 'Invalid PDF image dimensions.')
          }
          result = { width, height }
        } else if (request.type === 'search') {
          if (!searchResult(data.search, new Set(request.input.pages.map(page => page.sourceIndex)))) {
            throw new WasmProtocolError('WASM_PROTOCOL_MISMATCH', 'Invalid PDF search result.')
          }
          result = data.search
        } else if (request.type === 'contentLayout' || request.type === 'contentAutoFitLayout') {
          const body = request.input.object.body
          const sourceRecords = body?.kind === PdfObjectKind.TABLE ? body.cells
            : body?.kind === PdfObjectKind.PARAGRAPH ? body.blocks : body?.kind === PdfObjectKind.LIST ? body.items : []
          const sources = new Map(sourceRecords.map(record => [record.id, record.text]))
          const ids = new Set(sources.keys())
          const rectangle = (value: unknown): value is [number, number, number, number] => Array.isArray(value) && value.length === 4
            && value.every(entry => typeof entry === 'number' && Number.isFinite(entry) && entry >= -1e-8 && entry <= 1 + 1e-8)
            && value[0] < value[2] && value[1] < value[3]
          const color = (value: unknown) => Array.isArray(value) && value.length === 3
            && value.every(entry => typeof entry === 'number' && Number.isFinite(entry) && entry >= 0 && entry <= 1)
          let fragments = 0, glyphs = 0, carets = 0, markers = 0, payloadBytes = 0
          const encoder = new TextEncoder()
          // Logical DTO payload only; native allocation and browser object overhead are measured separately.
          const retain = (bytes: number) => (payloadBytes += bytes) <= 16 * 1024 * 1024
          const finiteTuple = (value: unknown, size: number): value is number[] => Array.isArray(value) && value.length === size
            && value.every(entry => typeof entry === 'number' && Number.isFinite(entry))
          const caretLine = (value: unknown) => finiteTuple(value, 4)
            && (value[0] === value[2] && value[1] !== value[3] || value[1] === value[3] && value[0] !== value[2])
          const lineNumber = (value: unknown) => typeof value === 'number' && Number.isSafeInteger(value) && value >= 0 && value <= 65_536
          const boundary = (text: string, offset: number) => offset === 0 || offset === text.length
            || !(text.charCodeAt(offset - 1) >= 0xd800 && text.charCodeAt(offset - 1) <= 0xdbff
              && text.charCodeAt(offset) >= 0xdc00 && text.charCodeAt(offset) <= 0xdfff)
          if (!Array.isArray(data.records) || data.records.length > ids.size || data.records.some(record => {
            if (!isWasmRecord(record) || typeof record.id !== 'string' || !ids.delete(record.id)
              || !rectangle(record.bounds) || !retain(128 + encoder.encode(record.id).length)) return true
            const source = sources.get(record.id)!
            let recordGlyphs = 0
            if (record.editorBounds !== undefined && (!rectangle(record.editorBounds)
              || record.editorBounds[0] > record.bounds[0] + 1e-8 || record.editorBounds[1] > record.bounds[1] + 1e-8
              || record.editorBounds[2] < record.bounds[2] - 1e-8 || record.editorBounds[3] < record.bounds[3] - 1e-8)) return true
            if (record.markers !== undefined) {
              if (!Array.isArray(record.markers) || record.markers.length > 128 || (markers += record.markers.length) > 65_536) return true
              for (const marker of record.markers) {
                if (!isWasmRecord(marker)) return true
                if (marker.kind === 'text') {
                  if (typeof marker.text !== 'string' || !marker.text || marker.text.length > 8192 || !finiteTuple(marker.origin, 2)
                    || typeof marker.fontName !== 'string' || !marker.fontName.trim() || marker.fontName.length > 1024
                    || encoder.encode(marker.fontName).length > 1024
                    || typeof marker.fontSize !== 'number' || !Number.isFinite(marker.fontSize) || marker.fontSize <= 0 || marker.fontSize > 4096
                    || marker.horizontalScale !== undefined && (typeof marker.horizontalScale !== 'number' || !Number.isFinite(marker.horizontalScale))
                    || typeof marker.bold !== 'boolean' || typeof marker.italic !== 'boolean' || !color(marker.color)
                    || !retain(128 + encoder.encode(marker.text).length + encoder.encode(marker.fontName).length)) return true
                } else if (marker.kind === 'polygon') {
                  if (!Array.isArray(marker.points) || marker.points.length < 2 || marker.points.length > 64
                    || !marker.points.every(point => finiteTuple(point, 2)) || typeof marker.closed !== 'boolean'
                    || marker.fill !== null && !color(marker.fill) || marker.stroke !== null && !color(marker.stroke)
                    || marker.fill === null && marker.stroke === null
                    || typeof marker.lineWidth !== 'number' || !Number.isFinite(marker.lineWidth) || marker.lineWidth <= 0 || marker.lineWidth > 4096
                    || !retain(64 + marker.points.length * 16)) return true
                } else return true
              }
            }
            if (record.textBounds !== undefined && (!rectangle(record.textBounds)
              || record.textBounds[0] < record.bounds[0] - 1e-8 || record.textBounds[1] < record.bounds[1] - 1e-8
              || record.textBounds[2] > record.bounds[2] + 1e-8 || record.textBounds[3] > record.bounds[3] + 1e-8)) return true
            if (record.textRuns !== undefined) {
              if (!Array.isArray(record.textRuns) || record.textRuns.length > 16_384
                || (fragments += record.textRuns.length) > 65_536) return true
              const intervals: [number, number][] = []
              for (const run of record.textRuns) {
                if (!isWasmRecord(run) || typeof run.start !== 'number' || typeof run.end !== 'number'
                  || !Number.isSafeInteger(run.start) || !Number.isSafeInteger(run.end)
                  || run.start < 0 || run.start >= run.end || run.end > source.length
                  || !boundary(source, run.start) || !boundary(source, run.end)
                  || run.text !== source.slice(run.start, run.end) || !rectangle(run.bounds)
                  || run.bounds[0] < record.bounds[0] - 1e-8 || run.bounds[1] < record.bounds[1] - 1e-8
                  || run.bounds[2] > record.bounds[2] + 1e-8 || run.bounds[3] > record.bounds[3] + 1e-8
                  || typeof run.fontName !== 'string' || !run.fontName.trim() || run.fontName.length > 1024
                  || encoder.encode(run.fontName).length > 1024
                  || typeof run.fontSize !== 'number' || !Number.isFinite(run.fontSize) || run.fontSize <= 0 || run.fontSize > 4096
                  || run.horizontalScale !== undefined && (typeof run.horizontalScale !== 'number' || !Number.isFinite(run.horizontalScale))
                  || run.charSpacing !== undefined && (typeof run.charSpacing !== 'number' || !Number.isFinite(run.charSpacing))
                  || !['bold', 'italic', 'underline', 'strikeout'].every(key => typeof run[key] === 'boolean')
                  || run.baseline !== undefined && (typeof run.baseline !== 'string' || !['normal', 'subscript', 'superscript'].includes(run.baseline))
                  || run.textBackgroundColor !== undefined && !color(run.textBackgroundColor)
                  || !color(run.textColor) || !retain(176 + encoder.encode(run.text as string).length + encoder.encode(run.fontName).length)) return true
                if (run.glyphs !== undefined) {
                  if (!Array.isArray(run.glyphs) || (recordGlyphs += run.glyphs.length) > 65_536
                    || (glyphs += run.glyphs.length) > 65_536) return true
                  const ranges: [number, number][] = []
                  for (const glyph of run.glyphs) {
                    if (!isWasmRecord(glyph) || typeof glyph.start !== 'number' || typeof glyph.end !== 'number'
                      || !Number.isSafeInteger(glyph.start) || !Number.isSafeInteger(glyph.end)
                      || glyph.start < run.start || glyph.start >= glyph.end || glyph.end > run.end || glyph.end - glyph.start > 2
                      || !boundary(source, glyph.start) || !boundary(source, glyph.end) || !lineNumber(glyph.line)
                      || !finiteTuple(glyph.origin, 2) || !rectangle(glyph.bounds)
                      || glyph.bounds[0] < record.bounds[0] - 1e-8 || glyph.bounds[1] < record.bounds[1] - 1e-8
                      || glyph.bounds[2] > record.bounds[2] + 1e-8 || glyph.bounds[3] > record.bounds[3] + 1e-8
                      || !caretLine(glyph.leading) || !caretLine(glyph.trailing)) return true
                    const scalar = source.slice(glyph.start, glyph.end)
                    if ([...scalar].length !== 1 || glyph.displayText !== (scalar === '\t' ? '    ' : scalar)
                      || !retain(160 + encoder.encode(glyph.displayText as string).length)) return true
                    ranges.push([glyph.start, glyph.end])
                  }
                  ranges.sort((left, right) => left[0] - right[0])
                  if (ranges.some((range, index) => index > 0 && range[0] < ranges[index - 1]![1])) return true
                }
                intervals.push([run.start, run.end])
              }
              intervals.sort((left, right) => left[0] - right[0])
              if (intervals.some((range, index) => index > 0 && range[0] < intervals[index - 1]![1])) return true
            }
            if (record.textCarets !== undefined) {
              if (!Array.isArray(record.textCarets) || record.textCarets.length > 65_537
                || (carets += record.textCarets.length) > 65_537 || !retain(48 * record.textCarets.length)) return true
              for (const caret of record.textCarets) {
                if (!isWasmRecord(caret) || typeof caret.offset !== 'number' || !Number.isSafeInteger(caret.offset)
                  || caret.offset < 0 || caret.offset > source.length || !boundary(source, caret.offset)
                  || !lineNumber(caret.line) || !caretLine(caret.bounds)) return true
              }
            }
            if (record.cellStyle !== undefined) {
              if (body?.kind !== PdfObjectKind.TABLE || !isWasmRecord(record.cellStyle) || !color(record.textColor)) return true
              try {
                const resolved = normalizeCellStyle(record.cellStyle as PdfTableCellStyle)
                if (!resolved.fontFamily || !resolved.fontSize || !resolved.padding || !resolved.borders
                  || !retain(512 + encoder.encode(resolved.fontFamily).length)
                  || resolved.noFill !== true && !color(record.fill) || resolved.noFill && record.fill != null) return true
                record.cellStyle = resolved
              } catch { return true }
            }
            return record.textColor !== undefined && !color(record.textColor)
              || record.fill !== undefined && record.fill !== null && !color(record.fill)
          })) throw new WasmProtocolError('WASM_PROTOCOL_MISMATCH', 'Invalid PDF content record layout.')
          const records = data.records as unknown as readonly PdfContentRecordLayout[]
          if (request.type === 'contentAutoFitLayout') {
            const fit = data.autoFit
            if (!isWasmRecord(fit) || typeof fit.requiredHeight !== 'number' || !Number.isFinite(fit.requiredHeight) || fit.requiredHeight < 0
              || typeof fit.appliedHeight !== 'number' || !Number.isFinite(fit.appliedHeight) || fit.appliedHeight <= 0
              || fit.appliedHeight > request.input.autoFit.maximumHeight + 1e-8 || typeof fit.overflow !== 'boolean') {
              throw new WasmProtocolError('WASM_PROTOCOL_MISMATCH', 'Invalid PDF paragraph auto-fit layout. Rebuild the native PDF module.')
            }
            const targetHeight = Math.max(request.input.object.autoFitMinHeight ?? request.input.height, fit.requiredHeight)
            const expectedHeight = Math.min(targetHeight, request.input.autoFit.maximumHeight)
            const zoom = Number.isFinite(request.input.autoFit.zoom) && request.input.autoFit.zoom > 0 ? request.input.autoFit.zoom : 1
            const tolerance = Math.round(.375 / zoom * 12_700) / 12_700
            if (Math.abs(fit.appliedHeight - expectedHeight) > 1e-8
              || fit.overflow !== (targetHeight - request.input.autoFit.maximumHeight > tolerance)) {
              throw new WasmProtocolError('WASM_PROTOCOL_MISMATCH', 'Inconsistent PDF paragraph auto-fit geometry.')
            }
            result = { records, requiredHeight: fit.requiredHeight, appliedHeight: fit.appliedHeight, overflow: fit.overflow }
          } else result = records
        } else if (request.type === 'text') {
          if (!textSpans(data.spans)) throw new WasmProtocolError('WASM_PROTOCOL_MISMATCH', 'Invalid PDF text layer.')
          result = data.spans
        } else if (request.type === 'replace') {
          const validCount = (count: unknown): count is number => typeof count === 'number' && Number.isSafeInteger(count)
            && count >= 0 && count <= 16_000
          const response = data.replacements
          let sourceObjects = 0
          if (!Array.isArray(response) || response.length !== request.pages.length
            || !response.every((entry, index) => {
              if (!isWasmRecord(entry) || !validCount(entry.count) || !Array.isArray(entry.objects) || entry.objects.length > MAX_PDF_TEXT_REPLACEMENT_TARGETS) return false
              const page = request.pages[index]!
              if (page.includeSourceContentObjects) {
                if (!nativeContentObjects(entry.sourceContentObjects, 4000)
                  || entry.sourceContentObjects.some(object => object.sourceIndex !== page.sourceIndex)) return false
                sourceObjects += entry.sourceContentObjects.length
                if (sourceObjects > MAX_PDF_CONTENT_OBJECTS) return false
              } else if (entry.sourceContentObjects !== undefined) return false
              const sources = new Map(page.objects?.map(object => [object.id, object.text]))
              const ids = new Set(sources.keys())
              const last = page.edits.at(-1)!
              const objectCount = entry.objects.length
              const joined = last.occurrence !== undefined && objectCount > 1
              if (joined && (entry.count !== 0 || !last.joinAdjacentShows)) return false
              const mapped = joined && new Set(page.objects?.filter(target => target.sourceObjectId).map(target => target.id))
              const sourceOrder = new Map(page.objects?.map((target, i) => [target.id, target.sourceObjectId ? i : -1]))
              const split = new Map<number, { text: string; index: number; end: boolean; parts: number }>()
              let matched = ''
              const valid = entry.objects.every((object, position) => {
                if (!isWasmRecord(object) || typeof object.id !== 'string' || !ids.delete(object.id)
                  || !validCount(object.count) || !object.count || typeof object.text !== 'string') return false
                if (object.text.length > 65_536 || new TextEncoder().encode(object.text).length > 65_536) return false
                if (mapped && (!mapped.has(object.id) || object.count !== 1 || !object.edits)) return false
                if (object.edits !== undefined) {
                  if (!Array.isArray(object.edits) || object.edits.length !== object.count) return false
                  const source = sources.get(object.id)!
                  let end = 0, length = 0
                  const pieces: string[] = []
                  const boundary = (offset: number) => offset === 0 || offset === source.length
                    || !(source.charCodeAt(offset - 1) >= 0xd800 && source.charCodeAt(offset - 1) <= 0xdbff
                      && source.charCodeAt(offset) >= 0xdc00 && source.charCodeAt(offset) <= 0xdfff)
                  for (const edit of object.edits) {
                    if (!isWasmRecord(edit) || typeof edit.start !== 'number' || typeof edit.end !== 'number'
                      || !Number.isSafeInteger(edit.start) || !Number.isSafeInteger(edit.end)
                      || edit.start < end || edit.start >= edit.end || edit.end > source.length
                      || !boundary(edit.start) || !boundary(edit.end) || typeof edit.text !== 'string') return false
                    if (edit.joinId !== undefined) {
                      if (!validCount(edit.joinId) || !edit.joinId || !last.unmanagedSourceOnly || !last.joinTextStyles
                        || last.occurrence !== undefined || page.sourceIndex === null) return false
                      const prior = split.get(edit.joinId)
                      const index = sourceOrder.get(object.id) ?? -1
                      if (index < 0 || (prior ? !prior.end || index !== prior.index + 1 || edit.start !== 0
                        || edit.text !== '' : edit.end !== source.length || edit.text !== last.replacement)) return false
                      const text = (prior?.text ?? '') + source.slice(edit.start, edit.end)
                      if (text.length > 65_536) return false
                      split.set(edit.joinId, { text, index, end: edit.end === source.length, parts: (prior?.parts ?? 0) + 1 })
                    } else if (edit.text !== (joined && position ? '' : last.replacement)) return false
                    if (joined) {
                      if (position && edit.start !== 0 || position + 1 < objectCount && edit.end !== source.length) return false
                      matched += source.slice(edit.start, edit.end)
                      if (matched.length > 65_536) return false
                    }
                    length += edit.start - end + edit.text.length
                    if (length > 65_536) return false
                    pieces.push(source.slice(end, edit.start), edit.text)
                    end = edit.end
                  }
                  pieces.push(source.slice(end))
                  if (pieces.join('') !== object.text) return false
                }
                return true
              })
              const matches = (value: string) => last.matchCase ? value === last.query : value.toLowerCase() === last.query.toLowerCase()
              return valid && (!joined || matches(matched)) && [...split.values()].every(hit => hit.parts >= 2 && matches(hit.text))
            })) {
            throw new WasmProtocolError('WASM_PROTOCOL_MISMATCH', 'Invalid PDF text replacement counts.')
          }
          result = response as PdfNativeTextReplacement[]
        } else if (request.type === 'render' && request.input.boundsOnly) {
          const box = data.paintedBounds
          if (data.bytes !== undefined || !Array.isArray(box) || box.length !== 0 && (box.length !== 4
            || !Array.from(box).every(v => typeof v === 'number' && Number.isFinite(v) && v >= 0 && v <= 1)
            || box[0] >= box[2] || box[1] >= box[3])) {
            throw new WasmProtocolError('PDF_INVALID', 'Invalid PDF painted bounds.')
          }
          result = box.length ? Object.freeze([box[0], box[1], box[2], box[3]] as const) : null
        } else {
          const bytes = data.bytes
          if (!(bytes instanceof Uint8Array) || !(bytes.buffer instanceof ArrayBuffer)
            || bytes.byteOffset !== 0 || bytes.byteLength !== bytes.buffer.byteLength
            || bytes.byteLength > context.budget.maxOutputBytes) {
            throw new WasmProtocolError('PDF_INVALID', 'Invalid native PDF output.')
          }
          const pixels = bytes as Uint8Array<ArrayBuffer>
          if (request.type === 'render') {
            const { width, height } = data
            if (typeof width !== 'number' || typeof height !== 'number' || !Number.isSafeInteger(width) || !Number.isSafeInteger(height)
              || width < 1 || height < 1 || width > 8192 || height > 8192 || width * height * 4 !== pixels.length) {
              throw new WasmProtocolError('PDF_INVALID', 'Invalid PDF raster size.')
            }
            result = { width, height, pixels }
          } else if (request.type === 'readObjectImage') {
            const { format } = data
            if (format !== 'jpeg' && format !== 'png' || bytes.byteLength > 16 * 1024 * 1024
              || (format === 'jpeg' ? bytes[0] !== 0xff || bytes[1] !== 0xd8 || bytes[2] !== 0xff
                : ![0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a].every((value, index) => bytes[index] === value))) {
              throw new WasmProtocolError('PDF_INVALID', 'Invalid authored PDF image output.')
            }
            result = { format, bytes: bytes.buffer }
          } else if (request.type === 'download') {
            const { format, pages } = request.output
            if (format === 'rtf' && (bytes[0] !== 0x7b || bytes[1] !== 0x5c || bytes[2] !== 0x72 || bytes[3] !== 0x74 || bytes[4] !== 0x66)
              || format === 'docx' && (bytes[0] !== 0x7b || bytes[bytes.length - 1] !== 0x7d)
              || format === 'pdfa' && (bytes[0] !== 0x25 || bytes[1] !== 0x50 || bytes[2] !== 0x44 || bytes[3] !== 0x46 || bytes[4] !== 0x2d)
              || (format === 'jpg' || format === 'png') && (pages.length > 1 ? bytes[0] !== 0x50 || bytes[1] !== 0x4b
              : format === 'png' ? bytes[0] !== 0x89 || bytes[1] !== 0x50 || bytes[2] !== 0x4e || bytes[3] !== 0x47
                : bytes[0] !== 0xff || bytes[1] !== 0xd8 || bytes[2] !== 0xff)) {
              throw new WasmProtocolError('PDF_INVALID', 'Invalid native PDF download.')
            }
            result = pixels
          } else {
            if (bytes[0] !== 0x25 || bytes[1] !== 0x50 || bytes[2] !== 0x44 || bytes[3] !== 0x46 || bytes[4] !== 0x2d) {
              throw new WasmProtocolError('PDF_INVALID', 'Invalid native PDF output.')
            }
            if (request.type === 'merge' || request.type === 'copyPage') {
              if (!Array.isArray(data.warnings) || data.warnings.length > 256 || !data.warnings.every(warning =>
                typeof warning === 'string' && warning.length <= 256)) throw new WasmProtocolError('PDF_INVALID', 'Invalid PDF page-operation diagnostics.')
              result = { bytes: pixels, warnings: data.warnings }
            } else if (request.type === 'prepareSignature') result = preparedPdfSignature(pixels, data.signatureStart)
            else result = pixels
          }
        }
        options.onMetrics?.(data.metrics)
        options.signal?.throwIfAborted()
        finish(() => resolve(result), data.reusable === true)
      } catch (error) { fail(error) }
    }
    try {
      options.signal?.throwIfAborted()
      let retainedSourceKey: string | undefined
      if ((request.type === 'render' || request.type === 'text') && request.source && reusableFactories.has(createWorker)) {
        retainedSourceKey = retainedSourceKeys.get(request.source) ?? context.requestId
        retainedSourceKeys.set(request.source, retainedSourceKey)
      }
      worker.postMessage({ ...request, context, moduleUrl, ...(retainedSourceKey === undefined ? {} : { retainedSourceKey }) })
    } catch (error) { fail(error) }
  })
}

// Native PDF parsing and rasterization share an admission slot across workbenches.
// A pending viewport or thumbnail request holds only a Blob reference.
const pdfWaiters: Array<() => void> = []
let pdfWorkerActive = false
function releasePdfWorker(): void {
  const next = pdfWaiters.shift()
  if (next) next()
  else pdfWorkerActive = false
}

function reservePdfWorker(signal?: AbortSignal): Promise<() => void> {
  return new Promise((resolve, reject) => {
    signal?.throwIfAborted()
    if (!pdfWorkerActive) {
      pdfWorkerActive = true
      resolve(releasePdfWorker)
      return
    }
    const start = () => {
      signal?.removeEventListener('abort', abort)
      resolve(releasePdfWorker)
    }
    const abort = () => {
      const index = pdfWaiters.indexOf(start)
      if (index >= 0) pdfWaiters.splice(index, 1)
      reject(signal?.reason)
    }
    pdfWaiters.push(start)
    signal?.addEventListener('abort', abort, { once: true })
  })
}
