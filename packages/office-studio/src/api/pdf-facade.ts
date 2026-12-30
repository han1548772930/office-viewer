import { PdfAnnotationType, PdfObjectKind } from '../features/pdf/pdf-kinds.ts'
import { mapPdfRecording, recordingReferences, type PdfRecordingMapping, type PdfRecordingSource, type PdfRecordingTake } from '../features/pdf/pdf-cross-recording.ts'
import { assertSignedPdf, signPdfReservation } from '../features/pdf/pdf-certificate-signing.ts'
import { capturePdfOutputRequest, snapshotPdfOutputOptions } from './pdf-output-request.ts'
import { assertPdfControlData } from '../features/pdf/pdf-control-data.ts'
import { workbookCommandParamsSignature } from './workbook-command-guards.ts'
import { PDF_SEQUENCE_COMMANDS, PdfCommandRecording, PdfSequenceBindings, pdfSequenceSnapshot, type PdfExtensionCapabilities, type PdfSequenceCommand, type PdfSequenceRequest, type PdfSequenceResult, type PdfSequenceStep, type RecordedPdfImage } from '../features/pdf/pdf-command-sequence.ts'
import { retainPdfMentions } from '../features/pdf/pdf-annotation-mentions.ts'
import { pdfElementSlots, pdfElementStack, projectPdfElementStack, pdfStackProjectionOwner, validPdfElementStack, type PdfElementLayer, type PdfElementSlot } from '../features/pdf/pdf-element-stack.ts'
export type { PdfElementLayer, PdfElementSlot } from '../features/pdf/pdf-element-stack.ts'
import { pdfLinkAppearancePlan, pdfLinkTranslation, type PdfLinkTransformPreview } from '../features/pdf/pdf-link-appearance.ts'
import { previewAnnotationTransform, withAnnotationReplacement, type PdfAnnotationTransformPreview } from '../features/pdf/pdf-annotation-transform.ts'
import { shallowRef, watch, type ShallowRef } from 'vue'
import type { Disposable } from './events.ts'
import type { OfficeStudio } from './office-studio.ts'
import { getPdfDividers, insertPdfDivider, FPdfDivider, type PdfDividerInsertOptions } from './pdf-divider.ts'
import { type PdfTextEdit, changePdfPages, normalizePdfTextEdit, pdfTextEditsBeforeObjects, validatePdfTextEdits } from '../features/pdf/pdf-page-plan.ts'
import type { PdfPage, PdfPageChange } from '../features/pdf/pdf-page-plan.ts'
import { borrowPdfThumbnailWorker } from '../features/pdf/pdf-thumbnail-worker.ts'
import { createNativePdfWorkerFactory, disposeNativePdfWorkerFactory, runNativePdf } from '../features/pdf/pdf-native-client.ts'
import type {
  NativePdfLink, NativePdfOutlineEntry, NativePdfTaskOptions, NativePdfWritePage, PdfDocumentInformation,
  NativePdfPageFrameEdit, NativePdfRedactionPage, PdfFilePermissionSettings, PdfInspection, PdfMetadataPatch, PdfOutlineEntry,
  PdfPaintedBounds, PdfRenderedPage, PdfSearchOutcome, PdfTextSpan, PdfContentRecordLayout, NativePdfContentAutoFitLayout,
} from '../features/pdf/pdf-native-client.ts'
import { pdfPageLabel } from '../features/pdf/pdf-page-labels.ts'
import { isPdfLinkBounds, MAX_AUTHORED_LINKS, normalizedPdfUri, normalizePdfLinkTarget, pdfLinkBounds, pdfLinkPositionBounds, translatedPdfLinkGeometry, rotatedLinkRectangle } from '../features/pdf/pdf-link-model.ts'
import type { PdfAuthoredLink, PdfLinkAction, PdfLinkTarget, PdfNamedNavigation, PdfPageLink, PdfRectangle } from '../features/pdf/pdf-link-model.ts'
import { annotationThread, authoredPdfInkIds, MAX_PAGE_ANNOTATION_EDITS, normalizeAnnotation, rotateAnnotation, validateAnnotationEdits, validAnnotationId, visibleAnnotations } from '../features/pdf/pdf-annotation-model.ts'
import type { NativePdfAnnotation, NativePdfAnnotationEdit, PdfAnnotation, PdfAnnotationBounds, PdfAnnotationInput, PdfAuthoredAnnotation, PdfPoint } from '../features/pdf/pdf-annotation-model.ts'
import { isPdfBuiltinStamp, PDF_CUSTOM_IMAGE_STAMP, PDF_CUSTOM_TEXT_STAMP, validPdfStampText } from '../features/pdf/pdf-stamps.ts'
import { applyPdfFormOverrides, displayedPdfFormField, pdfFieldResetValue, nativeFormFieldsById, nativePdfFormDesign, normalizePdfFormValue,
  pdfFormOverrides, pdfFormTabOrder, samePdfFormValue, validPdfFieldId, validatePdfFieldValue } from '../features/pdf/pdf-form-model.ts'
import { displayedPdfFormActions, hiddenPdfResetFields, nativePdfResetTargets, preparePdfFormSubmission, type NativePdfFormSubmission, type PdfFormAction,
  type PdfFormSubmissionResult } from '../features/pdf/pdf-form-submission.ts'
import { createBrowserPdfFormSubmissionService } from '../features/pdf/pdf-browser-form-submission.ts'
import { officePluginsFor } from './office-plugins.ts'
import { OFFICE_PLATFORM_SERVICES } from './office-platform-services.ts'
import { isValidPdfImageCrop, pdfImageCropPatch, type PdfImageCropCommandParams } from '../features/pdf/pdf-image-crop.ts'
import { FPdfAnnotation, insertPdfAnnotation, type PdfAnnotationInsertOptions } from './pdf-annotation.ts'
import { FPdfImage, FPdfImageBuilder, type PdfImageBuilderInfo } from './pdf-image.ts'
import type { NativePdfFormDesign, NativePdfFormField, PdfFormDesignChange, PdfFormField, PdfFormValue, PdfFormValueSpec } from '../features/pdf/pdf-form-model.ts'
import { nativePdfOutlineEdits } from '../features/pdf/pdf-outline-model.ts'
import { normalizePdfDestination } from '../features/pdf/pdf-destination.ts'
import type { NativePdfOutlineEdit, PdfOutlineChange } from '../features/pdf/pdf-outline-model.ts'
import { pdfExportGroups, pdfExportPartName, pdfSelectedPageIndices } from '../features/pdf/pdf-page-selection.ts'
import { nativePdfDownload, pdfDownloadFileType, pdfDownloadRequiresCopy } from '../features/pdf/pdf-download-model.ts'
import type { PdfDownloadFormat, PdfDownloadSettings } from '../features/pdf/pdf-download-model.ts'
import { pdfDocxDocument } from '../features/pdf/pdf-docx-model.ts'
import { preparePdfOcr, preparePdfOcrPage, recognizePdfPage } from '../features/pdf/pdf-ocr-model.ts'
import type { NativePdfOcrPage, PdfEditableOcrOptions, PdfOcrOptions, PdfOcrSelection } from '../features/pdf/pdf-ocr-model.ts'
import { editablePdfPagesFromOcr } from '../features/pdf/pdf-ocr-editable-copy.ts'
import { contentImageAssets, contentObjectId, isPdfContentImageFormat, MAX_PAGE_CONTENT_OBJECTS, MAX_PDF_IMAGE_ASSETS, MAX_PDF_IMAGE_BYTES, normalizeContentObject, previewContentObjectTransform, rotateContentBounds, storedContentObjects,
  validateContentObjectEdits, visibleContentObjects } from '../features/pdf/pdf-content-object-model.ts'
import type { NativePdfContentObject, PdfContentImageAsset, PdfContentObject, PdfContentObjectInput, PdfContentObjectInsertion, PdfContentObjectTransformPreview, PdfVisualSignatureMethod } from '../features/pdf/pdf-content-object-model.ts'
import { pdfImageSourceType, readPdfBase64Image, resolvePdfImage, type PdfImageSourceOptions } from '../features/pdf/pdf-image-source.ts'
import { detectPdfImageFormat } from '../features/pdf/pdf-image-bytes.ts'
import { applyPdfSignerPins, checkPdfRevocation, checkPdfTimestamps } from '../features/pdf/pdf-signature-verification.ts'
import type { PdfNativeSignatureReport } from '../features/pdf/pdf-native-client.ts'
import { clearPdfSessionClipboard, normalizePdfClipboardBatch, normalizePdfObjectClipboard, type PdfObjectClipboardData } from '../features/pdf/pdf-object-clipboard.ts'
import { pdfClearFormattingPatch, pdfFormattingPatch, pdfObjectFormatting } from '../features/pdf/pdf-object-formatting.ts'
import { applyPdfObjectReplacements, countPdfObjectReplacements, pdfObjectReplacementTargets } from '../features/pdf/pdf-content-replacement.ts'
import { rebasePdfHistorySnapshots } from '../features/collaboration/pdf-history-rebase.ts'
import { changePdfPageNumbers, type PdfPageNumberChange } from '../features/pdf/pdf-page-numbering.ts'
import { getPdfTextBoxes, insertPdfTextBox, FPdfTextBox, type PdfTextBoxInsertOptions, getPdfLists, getPdfParagraphs, getPdfTables, insertPdfList, insertPdfParagraph, insertPdfTable,
  FPdfList, FPdfParagraph, FPdfTable, FPdfShape, type PdfListInsertOptions, type PdfParagraphInsertOptions, type PdfTableInsertOptions } from './pdf-structured-content.ts'
import { getPdfWordArts, insertPdfWordArt, FPdfWordArt, type PdfWordArtInsertOptions } from './pdf-word-art.ts'
import { getPdfCharts, insertPdfChart, FPdfChart } from './pdf-chart.ts'
import type { PdfPageElementPlacement } from './pdf-structured-content.ts'
import type { PdfChartData } from '../features/pdf/pdf-chart.ts'
import type { PdfStructuredContent } from '../features/pdf/pdf-structured-content.ts'
import { normalizePdfStructuredContent } from '../features/pdf/pdf-structured-content.ts'
import { replacePdfTextBoxText } from '../features/pdf/pdf-text-box-content.ts'
import { pdfContentTextBackdrop } from '../features/pdf/pdf-content-text-preview.ts'
import { outputNativePdfPrint, pdfPrintPages } from '../features/pdf/pdf-print.ts'
import type { PdfPrintOptions } from '../features/pdf/pdf-print.ts'
import { isPdfWorkbenchAction, PDF_WORKBENCH_ACTIONS, type PdfImageTransform, type PdfObjectNudgeDirection } from '../features/pdf/pdf-workbench-actions.ts'
import { PdfWorkbenchHosts } from '../features/pdf/pdf-workbench-hosts.ts'
import { pdfPageCopyCommandParts, type PdfCopyPageOutcome } from '../features/pdf/pdf-page-copy.ts'
import { pdfDefaultImageInsertionBounds, pdfImageInsertionRatio, pdfImagePlacementBounds, pdfImageCropFractions, type PdfImagePlacement } from '../features/pdf/pdf-image-insertion.ts'
import { OfficeCommandDisabledError } from '../platform/commands/command-availability.ts'
import { createWasmTaskControl } from '../platform/wasm/task-protocol.ts'

export interface PdfSubmitFormOptions extends NativePdfTaskOptions {
  /** Integer CSS pixel offsets from the displayed native button's upper-left corner. */
  readonly widgetPoint?: readonly [number, number]
}

export const PDF_COMMANDS = Object.freeze({
  runSequence: 'pdf.command.run-sequence',
  runSequenceAsync: 'pdf.command.run-sequence-async',
  startRecording: 'pdf.operation.start-recording',
  stopRecording: 'pdf.operation.stop-recording',
  cancelRecording: 'pdf.operation.cancel-recording',
  extensionCapabilities: 'pdf.operation.extension-capabilities',
  changePages: 'pdf.command.change-pages',
  pageNumbers: 'pdf.command.page-numbers',
  changePageFrame: 'pdf.command.change-page-frame',
  updateMetadata: 'pdf.command.update-metadata',
  editOutline: 'pdf.command.edit-outline',
  applyRedactions: 'pdf.command.apply-redactions',
  applyOcr: 'pdf.command.apply-ocr',
  recognizeText: 'pdf.command.recognize-text',
  exportEditableOcr: 'pdf.operation.export-editable-ocr',
  undo: 'pdf.command.undo',
  redo: 'pdf.command.redo',
  export: 'pdf.operation.export',
  downloadAs: 'pdf.operation.download-as',
  protect: 'pdf.operation.protect',
  removeProtection: 'pdf.operation.remove-protection',
  sanitize: 'pdf.operation.sanitize',
  inspectSignatures: 'pdf.operation.inspect-signatures',
  signCopy: 'pdf.operation.sign-copy',
  print: 'pdf.operation.print',
  search: 'pdf.operation.search',
  replaceText: 'pdf.command.replace-text',
  appendPages: 'pdf.command.append-pages',
  copyPage: 'pdf.command.copy-page',
  readText: 'pdf.operation.read-text',
  paintedBounds: 'pdf.operation.painted-bounds',
  layoutContent: 'pdf.operation.layout-content',
  layoutContentAutoFit: 'pdf.operation.layout-content-auto-fit',
  followLink: 'pdf.operation.follow-link',
  addLink: 'pdf.command.add-link',
  updateLink: 'pdf.command.update-link',
  removeLink: 'pdf.command.remove-link',
  addAnnotation: 'pdf.command.add-annotation',
  addImageStamp: 'pdf.command.add-image-stamp',
  updateAnnotation: 'pdf.command.update-annotation',
  moveElement: 'pdf.command.move-element',
  moveAnnotation: 'pdf.command.move-annotation',
  removeAnnotation: 'pdf.command.remove-annotation',
  clearInk: 'pdf.command.clear-active-page-ink',
  setFormFieldValue: 'pdf.command.set-form-field-value',
  submitForm: 'pdf.operation.submit-form',
  resetFormFields: 'pdf.command.reset-form-fields',
  clearFormFields: 'pdf.command.clear-form-fields',
  designFormFields: 'pdf.command.design-form-fields',
  addContentObject: 'pdf.command.add-content-object',
  copyContentObjects: 'pdf.operation.copy-content-objects',
  pasteContentObjects: 'pdf.command.paste-content-objects',
  removeContentObjects: 'pdf.command.remove-content-objects',
  copyContentObject: 'pdf.operation.copy-content-object',
  pasteContentObject: 'pdf.command.paste-content-object',
  updateContentObject: 'pdf.command.update-content-object',
  updateContentObjects: 'pdf.command.update-content-objects',
  removeContentObject: 'pdf.command.remove-content-object',
  moveContentObject: 'pdf.command.move-content-object',
  addImage: 'pdf.command.add-image',
  addVisualSignature: 'pdf.command.add-visual-signature',
  replaceImage: 'pdf.command.replace-image',
  cropImage: 'pdf.command.crop-image',
} as const)

type PdfSharedCapability = 'view' | 'edit' | 'export' | 'print' | 'copy'
type PdfMutationCapability = 'edit' | 'assemble' | 'annotate' | 'fill'
export type PdfCapability = PdfSharedCapability | PdfMutationCapability | 'save'
/** The host resolves roles from its own directory. Returning false can only restrict access. */
export type PdfFormFieldPermissionProvider = (context: Readonly<{
  unitId: string; userId: string; fieldId: string; pageIds: readonly string[]
}>) => boolean
export type PdfPermissionProvider = (context: Readonly<{
  unitId: string
  userId: string
  action: PdfSharedCapability
  operation?: PdfCapability
}>) => boolean
export interface PdfUnitOptions { id?: string; name?: string; makeCurrent?: boolean }
export interface PdfCreateOptions extends PdfUnitOptions { width?: number; height?: number }
export interface PdfOpenOptions extends PdfUnitOptions, NativePdfTaskOptions { password?: string }
export interface PdfExportOptions extends NativePdfTaskOptions {
  pageIds?: readonly string[]
  fileName?: string
  password?: string
  /** Authorizes a full-file copy under the PDF export permission. */
  asCopy?: boolean
}
export interface PdfSplitOptions extends NativePdfTaskOptions { fileName?: string }
export interface PdfDownloadOptions extends NativePdfTaskOptions, PdfDownloadSettings { fileName?: string }
export interface PdfProtectionOutputOptions extends NativePdfTaskOptions { fileName?: string }
export interface PdfProtectionOptions extends PdfProtectionOutputOptions, PdfFilePermissionSettings {
  openingPassword: string
  ownerPassword: string
}
export interface PdfRedactionSelection {
  /** Delete entire author objects intersecting area marks, including content outside the marks. */
  readonly removeIntersectingObjects?: boolean
  /** Requires edit and annotate. Only supported, fully covered annotations and complete reply chains are removed. */
  readonly removeCoveredAnnotations?: boolean
  readonly pageId: string
  readonly regions: NativePdfRedactionPage['regions']
}
export interface PdfSignOptions extends NativePdfTaskOptions { fileName?: string }

export interface PdfSanitizeOptions extends NativePdfTaskOptions {
  metadata?: boolean
  annotations?: boolean
  attachments?: boolean
  forms?: boolean
  /** Remove native page marks beyond a reduced CropBox in the downloaded copy. */
  croppedContent?: boolean
  /** Clear fully clipped samples of editable images in this copy, including alpha. */
  croppedImagePixels?: boolean
  /** Clear fully clipped pixels of direct, rectangularly clipped PDF page image XObjects. */
  nativeCroppedImagePixels?: boolean
  /** Remove default-off optional content from the downloaded copy. */
  hiddenLayers?: boolean
  fileName?: string
}
export interface PdfRenderOptions extends NativePdfTaskOptions {
  /** Select the configured thumbnail transport independently of queue priority. */
  thumbnail?: boolean
  dpi?: number
  includeAnnotations?: boolean
  /** Render one temporary object transform through the native writer without content/history changes. */
  contentObjectPreview?: PdfContentObjectTransformPreview
  /** Paint the native background without the validated transform target during a drag. */
  dragBackdrop?: boolean
  /** Temporary native annotation appearance. Requires view and annotation update permissions. */
  annotationPreview?: PdfAnnotationTransformPreview
  /** Temporary normalized position in the rotated page. */
  linkPreview?: PdfLinkTransformPreview
  /** Render the original page without one editable text box’s glyphs for a transparent input bridge. */
  editingTextBoxId?: string
  /** Native backing without one object's story text/markers; table fills and borders remain. */
  editingContentObjectId?: string
  /** Optional unpublished story for the same native backing, including table styles. */
  editingContentObjectBody?: PdfStructuredContent
  /** Unpublished object frame in the current display-page coordinates, paired with its story. */
  editingContentObjectBounds?: PdfAnnotationBounds
}
export interface PdfSearchOptions extends NativePdfTaskOptions { matchCase?: boolean; wholeWord?: boolean }
export interface PdfContentLayoutOptions extends NativePdfTaskOptions { body?: PdfStructuredContent }
export interface PdfImageInsertOptions extends PdfImageSourceOptions, PdfImagePlacement {
  /** Maximum fraction of either displayed page axis for the default centered frame; (0, 0.6]. */
  maxPageRatio?: number
  /** Alpha from zero to one for the inserted image. */
  opacity?: number
}
export interface PdfImageStampOptions extends NativePdfTaskOptions {
  opacity?: number
  /** Displayed-page center in normalized coordinates. */
  center?: PdfPoint
}
export interface PdfImageStampCommandParams {
  unitId: string; pageId: string; file: Blob; bounds?: PdfAnnotationBounds; options?: PdfImageStampOptions
}
export interface PdfImageInsertCommandParams {
  unitId: string
  pageId: string
  file: Blob
  /** Relative displayed-page coordinates; omit for the intrinsic, centered default frame. */
  bounds?: PdfAnnotationBounds
  options?: PdfImageInsertOptions
}
export interface PdfContentAutoFitOptions extends PdfContentLayoutOptions {
  /** View multiplier for the half-CSS-pixel overflow tolerance; 1 is 100%. */
  zoom?: number
}
/** Unpublished resizeShape preview in the current display-page coordinates. */
export interface PdfContentAutoFitLayout extends NativePdfContentAutoFitLayout {
  readonly bounds: PdfAnnotationBounds
}
export interface PdfReplaceOptions extends PdfSearchOptions {
  pageIds?: readonly string[]
  /** Zero-based occurrence in the single selected page's native text stream. */
  occurrence?: number
}
export interface PdfAppendOptions extends NativePdfTaskOptions { index?: number }
export interface PdfAppendOutcome { readonly pageIds: readonly string[]; readonly warnings: readonly string[] }
export type { PdfCopyPageCommandParams, PdfCopyPageOutcome } from '../features/pdf/pdf-page-copy.ts'
export type PdfPageFrameChange =
  | { type: 'crop'; pageId: string; bounds: PdfAnnotationBounds }
  | { type: 'resize'; pageId: string; width: number; height: number }
export type { PdfLinkQuad, PdfLinkAction, PdfLinkTarget, PdfNamedNavigation, PdfPageLink, PdfRectangle } from '../features/pdf/pdf-link-model.ts'
export type { PdfAnnotation, PdfAnnotationBounds, PdfAnnotationColor, PdfAnnotationInput, PdfAnnotationKind, PdfAnnotationQuad, PdfPoint } from '../features/pdf/pdf-annotation-model.ts'
export { PDF_BUILTIN_STAMPS } from '../features/pdf/pdf-stamps.ts'
export type { PdfBuiltinStamp } from '../features/pdf/pdf-stamps.ts'
export type { PdfFormDesignChange, PdfFormDesignField, PdfFormDesignWidget, PdfFormField, PdfFormKind, PdfFormValue } from '../features/pdf/pdf-form-model.ts'
export type { PdfContentObject, PdfContentObjectInput, PdfContentObjectKind, PdfContentAlignment, PdfContentDirection } from '../features/pdf/pdf-content-object-model.ts'
export type { PdfLinkTransformPreview } from '../features/pdf/pdf-link-appearance.ts'
export type { PdfAnnotationTransformPreview } from '../features/pdf/pdf-annotation-transform.ts'
export type { PdfContentObjectTransformPreview } from '../features/pdf/pdf-content-object-model.ts'
export type { PdfContentImage, PdfContentImageAsset, PdfContentImageFormat } from '../features/pdf/pdf-content-object-model.ts'
export type { PdfVisualSignatureMethod } from '../features/pdf/pdf-content-object-model.ts'
export type { PdfMetadataPatch } from '../features/pdf/pdf-native-client.ts'
export type { PdfFilePermissions, PdfFilePermissionSettings } from '../features/pdf/pdf-native-client.ts'
export type { PdfOutlineChange } from '../features/pdf/pdf-outline-model.ts'
export type { PdfDownloadFormat } from '../features/pdf/pdf-download-model.ts'

export interface PdfSnapshot {
  readonly version: 1
  readonly id: string
  readonly name: string
  readonly source: Blob | null
  readonly pages: readonly PdfPage[]
  readonly paperSize?: Readonly<Pick<PdfPage, 'width' | 'height'>>
  readonly imageAssets?: readonly PdfContentImageAsset[]
}

interface PdfContentState {
  source: Blob | null
  pages: readonly PdfPage[]
  information: PdfDocumentInformation | null
  outline: readonly NativePdfOutlineEntry[]
  links: ReadonlyMap<number, readonly NativePdfLink[]>
  annotations: ReadonlyMap<number, readonly NativePdfAnnotation[]>
  fields: readonly NativePdfFormField[]
  formSubmission?: NativePdfFormSubmission
  contentObjects: ReadonlyMap<number, readonly NativePdfContentObject[]>
  imageAssets: ReadonlyMap<string, PdfContentImageAsset>
}

interface PdfUnit extends PdfContentState {
  id: string
  name: string
  paperSize: Readonly<Pick<PdfPage, 'width' | 'height'>>
  revision: number
  before: PdfHistoryEntry[]
  after: PdfHistoryEntry[]
  tasks: Set<AbortController>
  permissions: Set<PdfPermissionProvider>
  listeners: Set<() => void>
  recording: ShallowRef<PdfCommandRecording | undefined>
  closeListeners: Set<() => void>
  writeGuards: Set<(before: PdfSnapshot, after: PdfSnapshot) => void>
  formGuards: Set<(fieldId: string, pageIds: readonly string[]) => boolean>
  permissionRevision: number
}

interface PdfHistoryEntry {
  requiresAnnotation?: boolean
  state: PdfContentState
  action: PdfMutationCapability
}

type PdfImageCommand = {
  pageId: string
  file: Blob
  options?: PdfImageInsertOptions & { center?: PdfPoint }
} & ({ id: string } | { bounds?: PdfAnnotationBounds; imageStamp?: true; visualSignature?: PdfVisualSignatureMethod; clipboardObject?: Readonly<PdfContentObjectInput> })

function pdfImageRequestValues(input: Readonly<Record<string, unknown>>): readonly unknown[] {
  const options = input.options as (PdfImageInsertOptions & { center?: PdfPoint }) | undefined
  return [input.pageId, input.file, 'id' in input, input.id, input.visualSignature, input.imageStamp, options?.center, JSON.stringify(options?.center), input.bounds, JSON.stringify(input.bounds),
    input.options, options?.signal, options?.imageSourceType, options?.maxPageRatio, options?.opacity, options?.budget, JSON.stringify(options?.budget),
    options?.id, options?.index, options?.left, options?.top, options?.width, options?.height, options?.rotation,
    options?.flipX, options?.flipY, options?.crop, JSON.stringify(options?.crop)]
}

const MAX_HISTORY = 100
const MAX_SOURCE_HISTORY_BYTES = 256 * 1024 * 1024
const DEFAULT_WIDTH = 595.28
const DEFAULT_HEIGHT = 841.89
// Keep focus observable even before the first PDF is opened. Merely observing
// it must not create a PdfUnits registry or register any PDF commands.
const pdfFocus = new WeakMap<OfficeStudio, ShallowRef<string | undefined>>()
function pdfFocusFor(studio: OfficeStudio): ShallowRef<string | undefined> {
  const owner = studio.authority
  let focus = pdfFocus.get(owner)
  if (!focus) { focus = shallowRef<string | undefined>(undefined); pdfFocus.set(owner, focus) }
  return focus
}

const registries = new WeakMap<OfficeStudio, PdfUnits>()
const defaultFormSubmission = createBrowserPdfFormSubmissionService()
let nextUnit = 0
function pdfRecordId(prefix: string): string {
  // Decimal suffixes keep existing native link and annotation ID contracts.
  const words = crypto.getRandomValues(new Uint32Array(4))
  const digits = Array.from(words, value => value.toString(16).padStart(8, '0')).join('')
  return `${prefix}-${BigInt(`0x${digits}`)}`
}

function idValue(value: string): string {
  if (typeof value !== 'string' || !value.trim() || value.length > 1024) throw new TypeError('Invalid PDF unit ID.')
  return value
}

function nameValue(value: string): string {
  if (typeof value !== 'string' || !value.trim() || value.length > 4096) throw new TypeError('Invalid PDF name.')
  return value
}

function adoptPages(pages: readonly PdfPage[]): readonly PdfPage[] {
  return Object.freeze(pages.map(page => Object.isFrozen(page) ? page : Object.freeze({ ...page })))
}

function indexSourcePages<T extends { sourceIndex: number }>(values: readonly T[] | undefined): ReadonlyMap<number, readonly T[]> {
  const byPage = new Map<number, T[]>()
  for (const value of values ?? []) {
    const list = byPage.get(value.sourceIndex)
    if (list) list.push(value)
    else byPage.set(value.sourceIndex, [value])
  }
  return byPage
}

function inspectedState(source: Blob | null, pages: readonly PdfPage[], inspection?: Omit<PdfInspection, 'pages'>,
  imageAssets: ReadonlyMap<string, PdfContentImageAsset> = new Map()): PdfContentState {
  const information = inspection?.information
  return { source, pages: adoptPages(pages), information: information ? Object.freeze({
    ...information,
    permissions: information.permissions ? Object.freeze({ ...information.permissions }) : null,
    readerPermissions: information.readerPermissions ? Object.freeze({ ...information.readerPermissions }) : null,
    ...(information.pageLabels ? { pageLabels: Object.freeze([...information.pageLabels]) } : {}),
    ...(information.nativePaintEdges && { nativePaintEdges: Object.freeze(information.nativePaintEdges.map(box => box
      ? Object.freeze([box[0], box[1], box[2], box[3]] as const) : null)) }),
    ocrPages: Object.freeze([...(information.ocrPages ?? [])]),
  }) : null,
    outline: inspection?.outline ?? [], links: indexSourcePages(inspection?.links),
    annotations: indexSourcePages(inspection?.annotations), fields: inspection?.fields ?? [], formSubmission: inspection?.formSubmission,
    contentObjects: indexSourcePages(inspection?.contentObjects), imageAssets }
}

function capturePdfContent(unit: PdfUnit): PdfContentState {
  const { source, pages, information, outline, links, annotations, fields, formSubmission, contentObjects, imageAssets } = unit
  return { source, pages, information, outline, links, annotations, fields, formSubmission, contentObjects, imageAssets }
}

function snapshotOfPdfUnit(unit: PdfUnit, content: PdfContentState = unit): PdfSnapshot {
  const { id, name, paperSize } = unit
  const { source, pages, imageAssets } = content
  const assets = contentImageAssets(pages, imageAssets)
  return { version: 1, id, name, source, pages, paperSize, ...(assets.length ? { imageAssets: Object.freeze(assets) } : {}) }
}

function annotationPlan(page: PdfPage, native: readonly NativePdfAnnotation[]): Pick<NativePdfWritePage, 'annotations' | 'removeAnnotationOrdinals' | 'annotationOrder'> {
  if (!page.annotations?.length && !page.removedAnnotations?.length && !page.annotationOrder?.length) return {}
  const byId = new Map(native.map(annotation => [annotation.id, annotation]))
  const replacements = new Set<string>()
  const annotations: NativePdfAnnotationEdit[] = (page.annotations ?? []).map(annotation => {
    const current = rotateAnnotation(annotation, page.rotation)
    const original = byId.get(annotation.id)
    if (original) {
      replacements.add(annotation.id)
      // Preserve imported appearances, streams and vendor fields for pure flag edits.
      // Replies keep the same parent reference in the original dictionary.
      const baseline = rotateAnnotation(original, page.rotation)
      const stateOnly = (current.visible !== undefined || current.locked !== undefined)
        && JSON.stringify(normalizeAnnotation({ ...baseline, visible: current.visible, locked: current.locked, parentId: current.parentId }))
          === JSON.stringify(normalizeAnnotation(current))
      return { ...current, replaceOrdinal: original.ordinal, ...(stateOnly ? { stateOnly } : {}) }
    }
    return current
  })
  return {
    annotations,
    ...(page.annotationOrder?.length && { annotationOrder: page.annotationOrder }),
    removeAnnotationOrdinals: (page.removedAnnotations ?? []).flatMap(id => {
      const original = byId.get(id)
      return !replacements.has(id) && original ? [original.ordinal] : []
    }),
  }
}

function textPagePlan(page: PdfPage): NativePdfWritePage {
  const { sourceIndex, width, height, rotation, textEdits, textEditsBeforeObjects, contentObjects, sourceContentObjectIds, blankFrameSourceIndex } = page
  return { sourceIndex, width, height, rotation,
    ...(page.elementStack && { elementStack: page.elementStack }),
    ...(blankFrameSourceIndex !== undefined ? { blankFrameSourceIndex } : {}),
    ...(textEdits?.length ? { textEdits } : {}), ...(contentObjects === undefined ? {} : { contentObjects }),
    ...(textEditsBeforeObjects === undefined ? {} : { textEditsBeforeObjects }),
    ...(sourceContentObjectIds === undefined ? {} : { sourceContentObjectIds }) }
}

function pagePlan(pages: readonly PdfPage[], sourceLinks: PdfUnit['links'], sourceAnnotations: PdfUnit['annotations']): NativePdfWritePage[] {
  const targetPages = new Map(pages.map(({ id }, index) => [id, index]))
  return pages.map(page => {
    const { sourceIndex, links, removedLinks } = page
    const plan: NativePdfWritePage = { ...textPagePlan(page),
      ...(page.formValues?.length ? { formValues: page.formValues } : {}),
      ...annotationPlan(page, sourceIndex === null ? [] : sourceAnnotations.get(sourceIndex) ?? []) }
    const source = sourceIndex === null ? [] : sourceLinks.get(sourceIndex) ?? []
    const replacements = new Set<string>()
    if (links?.length) {
      const authored: NonNullable<NativePdfWritePage['links']>[number][] = []
      for (const { id, bounds, target, preserveSourceTarget } of links) {
        const original = source.find(link => link.id === id)
        const replaceOrdinal = original?.ordinal
        const translation = original && pdfLinkTranslation(original.bounds, bounds)
        const replacement = replaceOrdinal === undefined ? {} : { replaceOrdinal, ...(translation && { translation }) }
        if (preserveSourceTarget && original) {
          const sourceTarget = original.target
          if (sourceTarget.kind === 'page' && !pages.some(page => page.sourceIndex === sourceTarget.sourceIndex)) continue
          authored.push({ id, bounds, target: { kind: 'original' }, ...replacement })
        } else if (target.kind !== 'page') authored.push({ id, bounds, target, ...replacement })
        else {
          const pageIndex = targetPages.get(target.pageId)
          if (pageIndex !== undefined) authored.push({ id, bounds, target: { kind: 'page', pageIndex, ...('destination' in target ? { destination: target.destination } : {}) }, ...replacement })
          else continue
        }
        if (replaceOrdinal !== undefined) replacements.add(id)
      }
      plan.links = authored
    }
    if (removedLinks?.length && sourceIndex !== null) {
      const removed = new Set(removedLinks)
      plan.removeLinkOrdinals = source.filter(link => removed.has(link.id) && !replacements.has(link.id)).map(link => link.ordinal)
    }
    return plan
  })
}

function cancelPdfTask(): DOMException { return new DOMException('PDF unit or revision changed.', 'AbortError') }

async function readPdfRemoteSource(source: string, limit: number, signal: AbortSignal, current: () => void): Promise<{ target: URL; bytes: ArrayBuffer; type: string }> {
  const target = new URL(source, globalThis.location?.href)
  if (target.protocol !== 'http:' && target.protocol !== 'https:') throw new TypeError('Invalid PDF input URL.')
  const { readRemoteSource } = await import('./office-conversion.ts')
  return { target, ...await readRemoteSource(target.href, { signal, current }, limit) }
}

function pdfFileFromRemoteSource({ target, bytes }: { target: URL; bytes: ArrayBuffer }): File {
  const part = target.pathname.split('/').at(-1) || 'import.pdf'
  let name = part
  try { name = decodeURIComponent(part) } catch { /* Retain literal filename. */ }
  return new File([bytes], name.replace(/[\\/\x00-\x1f]/g, '_'), { type: 'application/pdf' })
}

const outputCommands = new Set<string>([PDF_COMMANDS.export, PDF_COMMANDS.downloadAs, PDF_COMMANDS.print,
  PDF_COMMANDS.signCopy, PDF_COMMANDS.sanitize, PDF_COMMANDS.protect, PDF_COMMANDS.removeProtection, PDF_COMMANDS.exportEditableOcr])

const clipboardCommands = new Set<string>([PDF_COMMANDS.copyContentObject, PDF_COMMANDS.copyContentObjects,
  PDF_COMMANDS.pasteContentObject, PDF_COMMANDS.pasteContentObjects])

const nativeEditCommands = new Set<string>([PDF_COMMANDS.changePageFrame, PDF_COMMANDS.editOutline,
  PDF_COMMANDS.updateMetadata, PDF_COMMANDS.applyRedactions, PDF_COMMANDS.designFormFields, PDF_COMMANDS.replaceText])

/** Native edits, sequences and pastes advance their own revision on success. */
export function captureQueuedPdfRequest(studio: OfficeStudio, id: string, params: unknown) {
  const sequence = id === PDF_COMMANDS.runSequence || id === PDF_COMMANDS.runSequenceAsync
  const edit = nativeEditCommands.has(id)
  if (!outputCommands.has(id) && !clipboardCommands.has(id) && !sequence && !edit) return
  const units = registries.get(studio.authority)
  if (!units) throw cancelPdfTask()
  const target = units.capture(id, params)
  const paste = id === PDF_COMMANDS.pasteContentObject || id === PDF_COMMANDS.pasteContentObjects
  return { ...target, afterDelivery: paste || sequence || edit ? undefined : target.assertCurrent }
}

function pdfOutputCapability(options: unknown): 'save' | 'export' {
  if (!options || typeof options !== 'object') return 'save'
  const { asCopy, pageIds } = options as PdfExportOptions
  if (asCopy !== undefined && typeof asCopy !== 'boolean') throw new TypeError('Invalid PDF copy option.')
  return pageIds !== undefined || asCopy === true ? 'export' : 'save'
}

function pdfPassword(password: string): Uint8Array<ArrayBuffer> {
  if (typeof password !== 'string' || password.length > 127 || /[\u0000\ud800-\udfff]/u.test(password)) {
    throw new TypeError('Invalid PDF password.')
  }
  const bytes = new TextEncoder().encode(password)
  if (bytes.length > 127) {
    bytes.fill(0)
    throw new RangeError('PDF password exceeds 127 UTF-8 bytes.')
  }
  return bytes
}

export class FPdf {
  private readonly owner: PdfUnits
  private readonly unit: PdfUnit

  constructor(owner: PdfUnits, unit: PdfUnit) {
    this.owner = owner
    this.unit = unit
  }

  getId(): string { return this.unit.id }
  getName(): string { this.owner.assert(this.unit, 'view'); return this.unit.name }
  getPages(): readonly PdfPage[] { this.owner.assert(this.unit, 'view'); return this.unit.pages }
  getPageCount(): number { return this.getPages().length }
  /** Native logical label; unlabeled pages use their current physical number. */
  getPageLabel(pageId: string): string {
    const pages = this.getPages(), index = pages.findIndex(page => page.id === pageId)
    const page = pages[index]
    if (!page) throw new RangeError('PDF page not found.')
    return pdfPageLabel(page, index, this.unit.information?.pageLabels)
  }
  /** Move the focused workbench selection. No mounted selection means no mutation. */
  nudgeSelectedObject(direction: PdfObjectNudgeDirection, step: 1 | 10 = 1): boolean {
    this.owner.assert(this.unit, 'edit')
    return this.owner.commands.executeCommandSync(PDF_WORKBENCH_ACTIONS.nudgeObject, { unitId: this.unit.id, direction, step })
  }
  /** Transform the selected image through the same cancellable command as its Ribbon. */
  transformSelectedImage(transform: PdfImageTransform): boolean {
    this.owner.assert(this.unit, 'edit')
    const action = { 'rotate-left': PDF_WORKBENCH_ACTIONS.rotateImageLeft, 'rotate-right': PDF_WORKBENCH_ACTIONS.rotateImageRight,
      'flip-horizontal': PDF_WORKBENCH_ACTIONS.flipImageHorizontal, 'flip-vertical': PDF_WORKBENCH_ACTIONS.flipImageVertical }[transform]
    return !!action && this.owner.commands.executeCommandSync(action, { unitId: this.unit.id })
  }
  /** Cancel the active workbench formatting gesture without changing PDF content. */
  cancelFormatPainter(): boolean {
    this.owner.assert(this.unit, 'view')
    return this.owner.commands.executeCommandSync(PDF_WORKBENCH_ACTIONS.cancelFormatPainter, { unitId: this.unit.id })
  }
  /** Move the selected stamp's upper-left corner in normalized visible page coordinates. */
  moveSelectedStamp(at: PdfPoint): boolean {
    this.owner.assert(this.unit, 'annotate')
    return this.owner.commands.executeCommandSync(PDF_WORKBENCH_ACTIONS.moveStamp, { unitId: this.unit.id, at })
  }
  /** Sets the mounted workbench ink color through its cancellable UI command. */
  setInkColor(color: string): boolean {
    this.owner.assert(this.unit, 'annotate')
    return this.owner.commands.executeCommandSync(PDF_WORKBENCH_ACTIONS.inkColor, { unitId: this.unit.id, value: color })
  }
  changePageNumbers(change: PdfPageNumberChange): boolean {
    this.owner.assert(this.unit, 'edit')
    return this.owner.commands.executeCommandSync(PDF_COMMANDS.pageNumbers, { unitId: this.unit.id, change })
  }
  getPageByIndex(index: number): FPdfPage | null {
    const page = this.getPages()[index]
    return Number.isSafeInteger(index) && page ? new FPdfPage(this, page.id) : null
  }
  getPageById(pageId: string): FPdfPage | null {
    return this.getPages().some(page => page.id === pageId) ? new FPdfPage(this, pageId) : null
  }
  insertPage(index = this.getPageCount(), size?: Readonly<Pick<PdfPage, 'width' | 'height'>>): FPdfPage | null {
    const ids = new Set(this.getPages().map(page => page.id))
    let id: string
    do { id = pdfRecordId('pdf-page') } while (ids.has(id))
    return this.changePages({ type: 'insert', index, id, width: size?.width, height: size?.height }) ? new FPdfPage(this, id) : null
  }
  /** Insert an independent native page immediately after this stable page ID. */
  copyPageAsync(pageId: string, options: NativePdfTaskOptions = {}): Promise<PdfCopyPageOutcome | null> {
    return this.owner.copyPageThroughCommand(this.unit, pageId, options)
  }
  getRevision(): number { this.owner.assert(this.unit, 'view'); return this.unit.revision }
  getInformation(): Readonly<{ source: PdfDocumentInformation | null; pageCount: number; width: number; height: number }> {
    this.owner.assert(this.unit, 'view')
    const { width, height, rotation } = this.unit.pages[0]!
    return { source: this.unit.information, pageCount: this.unit.pages.length,
      width: rotation % 180 === 0 ? width : height, height: rotation % 180 === 0 ? height : width }
  }
  canSignCopy(): boolean {
    return !!officePluginsFor(this.owner.commands).findService(OFFICE_PLATFORM_SERVICES.pdfSigner)
      && !this.unit.information?.signed && !this.unit.information?.permissions
      && this.can('edit') && this.can('export') && this.can('copy')
      && !this.owner.commands.getCommandDisabledReasons(PDF_COMMANDS.signCopy, this.unit.id).length
  }
  signCopy(options: PdfSignOptions = {}): Promise<File> {
    return this.owner.signCopyThroughCommand(this.unit, options)
  }
  getDigitalSignaturesAsync(options: NativePdfTaskOptions = {}): Promise<readonly PdfNativeSignatureReport[]> {
    return this.owner.inspectSignaturesThroughCommand(this.unit, options)
  }
  getOutline(currentPageId?: string): readonly PdfOutlineEntry[] {
    this.owner.assert(this.unit, 'view')
    const pages = new Map(this.unit.pages.map(({ sourceIndex, id }) => [sourceIndex, id]))
    const current = this.unit.pages.findIndex(page => page.id === currentPageId)
    const resolve = (name: PdfNamedNavigation) => {
      const last = this.unit.pages.length - 1
      const index = name === 'first' ? 0 : name === 'last' ? last : current < 0 ? -1
        : name === 'next' ? Math.min(last, current + 1) : Math.max(0, current - 1)
      return this.unit.pages[index]?.id ?? null
    }
    return this.unit.outline.map(({ id, parentId, title, sourceIndex, expanded, destination, navigation }) => ({
      id, parentId, title, pageId: navigation ? resolve(navigation) : sourceIndex === null ? null : pages.get(sourceIndex) ?? null, expanded,
      ...(navigation && { navigation }),
      ...(destination === undefined ? {} : { destination: normalizePdfDestination(destination) }),
    }))
  }
  editOutline(changes: readonly PdfOutlineChange[], options: NativePdfTaskOptions = {}): Promise<boolean> {
    return this.owner.editOutlineThroughCommand(this.unit, changes, options)
  }
  applyRedactions(selections: readonly PdfRedactionSelection[], options: NativePdfTaskOptions = {}): Promise<boolean> {
    return this.owner.applyRedactionsThroughCommand(this.unit, selections, options)
  }
  canRecognizeText(): boolean {
    return !!this.owner.commands.pdfOcrFactory && this.can('copy') && this.can('edit')
      && !this.owner.commands.getCommandDisabledReasons(PDF_COMMANDS.recognizeText, this.unit.id).length
  }
  /** Add a searchable layer from a host-supplied recognition result. */
  applyOcr(selections: readonly PdfOcrSelection[], options: NativePdfTaskOptions = {}): Promise<boolean> {
    return this.owner.ocrThroughCommand(this.unit, options, selections)
  }
  /** Recognize document pages using the configured host service. */
  recognizeText(options: PdfOcrOptions = {}): Promise<boolean> {
    return this.owner.ocrThroughCommand(this.unit, options)
  }
  canExportEditableOcr(): boolean {
    return !!this.owner.commands.pdfOcrFactory && this.can('copy') && this.can('export')
      && !this.owner.commands.getCommandDisabledReasons(PDF_COMMANDS.exportEditableOcr, this.unit.id).length
  }
  exportEditableOcrAsync(options: PdfEditableOcrOptions = {}): Promise<File | null> {
    return this.owner.exportEditableOcrThroughCommand(this.unit, options)
  }
  getLinks(pageId: string): readonly PdfPageLink[] { return this.owner.links(this.unit, pageId) }
  followLink(pageId: string, linkId: string): PdfLinkTarget | null {
    this.owner.assert(this.unit, 'view')
    return this.owner.commands.executeCommandSync<{ unitId: string; pageId: string; linkId: string }, PdfLinkTarget | null | false>(
      PDF_COMMANDS.followLink, { unitId: this.unit.id, pageId, linkId },
    ) || null
  }
  addLink(pageId: string, rectangle: PdfRectangle, target: PdfLinkAction): string | null {
    this.owner.assert(this.unit, 'edit')
    return this.owner.commands.executeCommandSync<{ unitId: string; pageId: string; rectangle: PdfRectangle; target: PdfLinkAction }, string | false>(
      PDF_COMMANDS.addLink, { unitId: this.unit.id, pageId, rectangle, target },
    ) || null
  }
  removeLink(pageId: string, linkId: string): boolean {
    this.owner.assert(this.unit, 'edit')
    return this.owner.commands.executeCommandSync(PDF_COMMANDS.removeLink, { unitId: this.unit.id, pageId, linkId })
  }
  /** Move a link without changing its destination, size or disjoint hit regions. */
  moveLink(pageId: string, linkId: string, x: number, y: number): boolean {
    this.owner.assert(this.unit, 'edit')
    return this.owner.commands.executeCommandSync(PDF_COMMANDS.updateLink, { unitId: this.unit.id, pageId, linkId, position: { x, y } })
  }
  updateLink(pageId: string, linkId: string, target: PdfLinkAction): boolean {
    this.owner.assert(this.unit, 'edit')
    return this.owner.commands.executeCommandSync(PDF_COMMANDS.updateLink, { unitId: this.unit.id, pageId, linkId, target })
  }
  getAnnotations(pageId: string): readonly PdfAnnotation[] { return this.owner.annotations(this.unit, pageId) }
  addAnnotation(pageId: string, input: PdfAnnotationInput, insertion?: PdfContentObjectInsertion): string | null {
    this.owner.assert(this.unit, 'annotate')
    return this.owner.commands.executeCommandSync<{ unitId: string; pageId: string; input: PdfAnnotationInput; insertion?: PdfContentObjectInsertion }, string | false>(
      PDF_COMMANDS.addAnnotation, { unitId: this.unit.id, pageId, input, ...(insertion && { insertion }) },
    ) || null
  }
  updateAnnotation(pageId: string, id: string, patch: Partial<PdfAnnotationInput>): boolean {
    this.owner.assert(this.unit, 'annotate')
    return this.owner.commands.executeCommandSync(PDF_COMMANDS.updateAnnotation, { unitId: this.unit.id, pageId, id, patch })
  }
  getElementOrder(pageId: string): readonly PdfElementSlot[] {
    const page = this.getPages().find(item => item.id === pageId)
    return page ? pdfElementSlots(page.elementStack, this.getContentObjects(pageId), this.getAnnotations(pageId)) : []
  }
  moveElement(pageId: string, layer: PdfElementLayer, id: string, index: number): boolean {
    const slots = this.getElementOrder(pageId)
    const from = slots.findIndex(slot => slot.layer === layer && slot.id === id)
    if (from < 0 || index === from || !Number.isSafeInteger(index) || index < 0 || index >= slots.length) return false
    if (slots.slice(Math.min(index, from), Math.max(index, from) + 1).every(slot => slot.layer === layer)) {
      const local = slots.slice(0, index).filter(slot => slot.layer === layer).length
      return layer === 'content' ? this.moveContentObject(pageId, id, local) : this.moveAnnotation(pageId, id, local)
    }
    return this.owner.commands.executeCommandSync(PDF_COMMANDS.moveElement, { unitId: this.unit.id, pageId, layer, id, index })
  }
  moveAnnotation(pageId: string, id: string, index: number): boolean {
    this.owner.assert(this.unit, 'annotate')
    return this.owner.commands.executeCommandSync(PDF_COMMANDS.moveAnnotation, { unitId: this.unit.id, pageId, id, index })
  }
  removeAnnotation(pageId: string, id: string): boolean {
    this.owner.assert(this.unit, 'annotate')
    return this.owner.commands.executeCommandSync(PDF_COMMANDS.removeAnnotation, { unitId: this.unit.id, pageId, id })
  }
  /** Whether the page contains newly authored ink that can be cleared. */
  canClearInk(pageId: string): boolean {
    return this.can('annotate') && !this.owner.commands.getCommandDisabledReasons(PDF_COMMANDS.clearInk, this.unit.id).length
      && this.owner.hasAuthoredInk(this.unit, pageId)
  }
  /** Clears this page's newly authored ink and its replies in one history entry. */
  clearInk(pageId: string): boolean {
    this.owner.assert(this.unit, 'annotate')
    return this.owner.commands.executeCommandSync(PDF_COMMANDS.clearInk, { unitId: this.unit.id, pageId })
  }
  getFormFieldsInTabOrder(pageId?: string): readonly PdfFormField[] { return pdfFormTabOrder(this.getFormFields(pageId)) }
  getFormFields(pageId?: string): readonly PdfFormField[] { return this.owner.formFields(this.unit, pageId) }
  registerFormFieldPermissionProvider(provider: PdfFormFieldPermissionProvider): Disposable {
    this.owner.assert(this.unit, 'view')
    return this.owner.provideFormFieldPermission(this.unit, provider)
  }
  refreshFormFieldPermissions(): void {
    this.owner.assert(this.unit, 'view')
    this.owner.refreshPermission(this.unit.id)
  }
  getFormActions(pageId?: string): readonly PdfFormAction[] {
    this.owner.assert(this.unit, 'view')
    const transport = officePluginsFor(this.owner.commands).findService(OFFICE_PLATFORM_SERVICES.pdfFormSubmission)
    const actions = displayedPdfFormActions(this.unit.formSubmission, this.unit.pages, transport?.supportsPdfGetBody === true, transport?.formats)
    return pageId === undefined ? actions : actions.filter(action => action.pageId === pageId)
  }
  submitFormAsync(actionId: string, options?: PdfSubmitFormOptions): Promise<PdfFormSubmissionResult | null> {
    return this.owner.submitFormThroughCommand(this.unit, actionId, options)
  }
  setFormFieldValue(fieldId: string, value: PdfFormValue): boolean {
    this.owner.assert(this.unit, 'fill')
    return this.owner.commands.executeCommandSync(PDF_COMMANDS.setFormFieldValue, { unitId: this.unit.id, fieldId, value })
  }
  canResetFormByAction(actionId: string): boolean {
    return this.can('fill') && this.owner.resetActionTargets(this.unit, actionId).length > 0
  }
  /** Resolve a native button at invocation time, independently of SubmitForm. */
  resetFormByAction(actionId: string): boolean {
    this.owner.assert(this.unit, 'fill')
    return this.owner.commands.executeCommandSync(PDF_COMMANDS.resetFormFields, { unitId: this.unit.id, actionId })
  }
  resetFormFields(fieldIds?: readonly string[]): boolean {
    this.owner.assert(this.unit, 'fill')
    return this.owner.commands.executeCommandSync(PDF_COMMANDS.resetFormFields, { unitId: this.unit.id, fieldIds })
  }
  clearFormFields(fieldIds?: readonly string[]): boolean {
    this.owner.assert(this.unit, 'fill')
    return this.owner.commands.executeCommandSync(PDF_COMMANDS.clearFormFields, { unitId: this.unit.id, fieldIds })
  }
  designFormFields(change: PdfFormDesignChange, options: NativePdfTaskOptions = {}): Promise<boolean> {
    return this.owner.designFormFieldsThroughCommand(this.unit, change, options)
  }
  getContentObjects(pageId: string): readonly PdfContentObject[] { return this.owner.contentObjects(this.unit, pageId) }
  /** Snapshot a page selection in layer order, including its image resources. */
  copyContentObjects(pageId: string, ids: readonly string[], options?: NativePdfTaskOptions): Promise<readonly PdfObjectClipboardData[] | null> {
    return this.owner.copyObjectsThroughCommand(this.unit, pageId, ids, options)
  }
  /** Insert all objects as a single undoable edit. Coordinates are relative to the displayed target page. */
  pasteContentObjects(pageId: string, data: readonly PdfObjectClipboardData[], options?: NativePdfTaskOptions): Promise<readonly string[] | null> {
    return this.owner.pasteObjectsThroughCommand(this.unit, pageId, data, options)
  }
  removeContentObjects(pageId: string, ids: readonly string[]): boolean {
    this.owner.assert(this.unit, 'edit')
    return this.owner.commands.executeCommandSync(PDF_COMMANDS.removeContentObjects, { unitId: this.unit.id, pageId, ids: [...ids] })
  }
  copyContentObject(pageId: string, id: string, options?: NativePdfTaskOptions): Promise<PdfObjectClipboardData | null> {
    return this.owner.copyObjectThroughCommand(this.unit, pageId, id, options)
  }
  pasteContentObject(pageId: string, data: PdfObjectClipboardData, options?: NativePdfTaskOptions): Promise<string | null> {
    return this.owner.pasteObjectThroughCommand(this.unit, pageId, data, options)
  }
  addContentObject(pageId: string, input: PdfContentObjectInput, insertion?: PdfContentObjectInsertion): string | null {
    this.owner.assert(this.unit, 'edit')
    return this.owner.commands.executeCommandSync<{ unitId: string; pageId: string; input: PdfContentObjectInput; insertion?: PdfContentObjectInsertion }, string | false>(
      PDF_COMMANDS.addContentObject, { unitId: this.unit.id, pageId, input, ...(insertion === undefined ? {} : { insertion }) },
    ) || null
  }
  updateContentObject(pageId: string, id: string, patch: Partial<PdfContentObjectInput>): boolean {
    this.owner.assert(this.unit, 'edit')
    return this.owner.commands.executeCommandSync(PDF_COMMANDS.updateContentObject, { unitId: this.unit.id, pageId, id, patch })
  }
  updateContentObjects(pageId: string, updates: readonly { id: string; patch: Partial<PdfContentObjectInput> }[]): boolean {
    this.owner.assert(this.unit, 'edit')
    return this.owner.commands.executeCommandSync(PDF_COMMANDS.updateContentObjects, { unitId: this.unit.id, pageId, updates: updates.map(item => ({ id: item.id, patch: item.patch })) })
  }
  cropImage(pageId: string, objectId: string, assetId: string, crop: PdfAnnotationBounds | null, revision = this.getRevision(),
    current?: () => boolean): boolean {
    this.owner.assert(this.unit, 'edit')
    return this.owner.cropImageThroughCommand(this.unit, { unitId: this.unit.id, pageId, objectId, assetId, crop, revision }, current)
  }
  removeContentObject(pageId: string, id: string): boolean {
    this.owner.assert(this.unit, 'edit')
    return this.owner.commands.executeCommandSync(PDF_COMMANDS.removeContentObject, { unitId: this.unit.id, pageId, id })
  }
  moveContentObject(pageId: string, id: string, index: number): boolean {
    this.owner.assert(this.unit, 'edit')
    return this.owner.commands.executeCommandSync(PDF_COMMANDS.moveContentObject, { unitId: this.unit.id, pageId, id, index })
  }
  /** Insert at its intrinsic size, centered within 60% of the page, unless bounds are supplied. */
  async addImage(pageId: string, file: Blob | string, bounds?: PdfAnnotationBounds, options: PdfImageInsertOptions = {}): Promise<string | null> {
    const result = typeof file === 'string'
      ? await this.owner.insertRemoteImageThroughCommand(this.unit, pageId, file, bounds, options)
      : await this.owner.imageThroughCommand(this.unit, { pageId, file, bounds, options })
    return typeof result === 'string' ? result : null
  }
  async addImageStamp(pageId: string, file: Blob, bounds?: PdfAnnotationBounds, options: PdfImageStampOptions = {}): Promise<string | null> {
    const result = await this.owner.imageThroughCommand(this.unit, { pageId, file, bounds, imageStamp: true, options })
    return typeof result === 'string' ? result : null
  }
  /** Insert the image of a visible signature onto the page. */
  async addVisualSignature(pageId: string, file: Blob, bounds: PdfAnnotationBounds, method: PdfVisualSignatureMethod,
    options: NativePdfTaskOptions = {}): Promise<string | null> {
    if (!['drawn', 'typed', 'image'].includes(method)) throw new TypeError('Invalid PDF visual signature method.')
    const result = await this.owner.imageThroughCommand(this.unit, { pageId, file, bounds, visualSignature: method, options })
    return typeof result === 'string' ? result : null
  }
  async replaceImage(pageId: string, id: string, file: Blob | string, options: PdfImageSourceOptions = {}): Promise<boolean> {
    if (typeof file === 'string') return this.owner.replaceRemoteImageThroughCommand(this.unit, pageId, id, file, options)
    return !!await this.owner.imageThroughCommand(this.unit, { pageId, id, file, options })
  }
  canUndo(): boolean {
    const entry = this.unit.before.at(-1)
    return !!entry && this.can(entry.action) && (!entry.requiresAnnotation || this.can('annotate'))
      && !this.owner.commands.getCommandDisabledReasons(PDF_COMMANDS.undo, this.unit.id).length
  }
  canRedo(): boolean {
    const entry = this.unit.after.at(-1)
    return !!entry && this.can(entry.action) && (!entry.requiresAnnotation || this.can('annotate'))
      && !this.owner.commands.getCommandDisabledReasons(PDF_COMMANDS.redo, this.unit.id).length
  }
  subscribe(listener: () => void): Disposable { return this.owner.subscribe(this.unit, listener) }
  /** Visible page paint in normalized display coordinates, excluding annotations. */
  getPaintedBounds(pageId: string, options: NativePdfTaskOptions = {}): Promise<PdfPaintedBounds | null> {
    return this.owner.paintBoundsThroughCommand(this.unit, pageId, options)
  }
  renderPage(pageId: string, options: PdfRenderOptions = {}): Promise<PdfRenderedPage> {
    return this.owner.renderPage(this.unit, pageId, options)
  }
  /** Source pixels are optional. Restricted documents still support native transform previews. */
  getImagePreviewSource(pageId: string, id: string, options: NativePdfTaskOptions = {}): Promise<Blob | undefined> {
    return this.owner.imagePreviewSource(this.unit, pageId, id, options)
  }
  /** Whether this Office Studio instance has a print request in progress. */
  isPrinting(): boolean { return this.owner.isPrinting() }
  /** Returns true after the browser dispatches afterprint. */
  print(options: PdfPrintOptions = {}): Promise<boolean> { return this.owner.printThroughCommand(this.unit, options) }
  search(query: string, options: PdfSearchOptions = {}): Promise<PdfSearchOutcome> {
    return this.owner.searchThroughCommand(this.unit, query, options)
  }
  replaceText(query: string, replacement: string, options: PdfReplaceOptions = {}): Promise<number> {
    return this.owner.replaceThroughCommand(this.unit, query, replacement, options)
  }
  appendPdf(files: File | readonly File[], options: PdfAppendOptions = {}): Promise<PdfAppendOutcome> {
    return this.owner.appendThroughCommand(this.unit, files, options)
  }
  getPageText(pageId: string, options: NativePdfTaskOptions = {}): Promise<readonly PdfTextSpan[]> {
    return this.owner.readTextThroughCommand(this.unit, pageId, options)
  }

  /** Returns native layout rectangles for editable records, optionally using an uncommitted body. */
  getContentLayout(pageId: string, objectId: string, options: PdfContentLayoutOptions = {}): Promise<readonly PdfContentRecordLayout[]> {
    return this.owner.layoutContentThroughCommand(this.unit, pageId, objectId, options)
  }
  /** Measures a resizeShape story without publishing content or history. */
  getContentAutoFitLayout(pageId: string, objectId: string, options: PdfContentAutoFitOptions = {}): Promise<PdfContentAutoFitLayout> {
    return this.owner.layoutContentThroughCommand(this.unit, pageId, objectId, options, 'resizeShape')
  }

  can(action: PdfCapability): boolean {
    try { this.owner.assert(this.unit, action); return true }
    catch { return false }
  }

  /** Begin a copy-authorized recording for the current user and unit. */
  startRecording(): boolean {
    this.owner.assert(this.unit, 'copy')
    return this.owner.commands.executeCommandSync(PDF_COMMANDS.startRecording, { unitId: this.unit.id })
  }
  isRecording(): boolean {
    return this.unit.recording.value?.user === this.owner.commands.currentUserId
  }
  stopRecording(): readonly PdfSequenceStep[] {
    const user = this.owner.commands.currentUserId
    this.owner.assert(this.unit, 'copy')
    const steps = this.owner.commands.executeCommandSync<{ unitId: string }, readonly PdfSequenceStep[] | false>(
      PDF_COMMANDS.stopRecording, { unitId: this.unit.id })
    if (!steps) throw cancelPdfTask()
    this.owner.assert(this.unit, 'copy')
    if (this.owner.commands.currentUserId !== user) throw cancelPdfTask()
    return steps
  }
  cancelRecording(): boolean {
    this.owner.assert(this.unit, 'view')
    return this.owner.commands.executeCommandSync(PDF_COMMANDS.cancelRecording, { unitId: this.unit.id })
  }
  /** Execute synchronous editing steps with their own history entries. A failed step stops the sequence. */
  runSequence(steps: readonly PdfSequenceStep[]): PdfSequenceResult {
    this.owner.assert(this.unit, 'view')
    const request = pdfSequenceSnapshot({ unitId: this.unit.id, steps })
    return this.owner.commands.executeCommandSync<PdfSequenceRequest, PdfSequenceResult | false>(PDF_COMMANDS.runSequence, request)
      || { result: false, index: -1 }
  }
  /** Cooperatively replay the same editor steps, checking cancellation and revision before every write. */
  async runSequenceAsync(steps: readonly PdfSequenceStep[], options: { signal?: AbortSignal } = {}): Promise<PdfSequenceResult> {
    this.owner.assert(this.unit, 'view')
    return this.owner.sequenceThroughCommand(this.unit, pdfSequenceSnapshot({ unitId: this.unit.id, steps }), options.signal)
  }
  /** Descriptors are local to this studio and valid only for the selected take and source revision. */
  getRecordingSources(): readonly PdfRecordingSource[] { return this.owner.recordingSources(this.unit) }
  async replayRecordingFrom(source: PdfRecordingSource, mapping: PdfRecordingMapping,
    options: { signal?: AbortSignal } = {}): Promise<PdfSequenceResult> {
    return this.owner.replayFrom(this.unit, source, mapping, options.signal)
  }
  getExtensionCapabilities(): PdfExtensionCapabilities {
    this.owner.assert(this.unit, 'view')
    const result = this.owner.commands.executeCommandSync<{ unitId: string }, PdfExtensionCapabilities | false>(
      PDF_COMMANDS.extensionCapabilities, { unitId: this.unit.id })
    if (!result) throw cancelPdfTask()
    return result
  }

  changePages(change: PdfPageChange): boolean {
    this.owner.assert(this.unit, 'assemble')
    return this.owner.commands.executeCommandSync(PDF_COMMANDS.changePages, { unitId: this.unit.id, change })
  }
  changePageFrame(change: PdfPageFrameChange, options: NativePdfTaskOptions = {}): Promise<boolean> {
    return this.owner.changePageFrameThroughCommand(this.unit, change, options)
  }
  updateMetadata(patch: PdfMetadataPatch, options: NativePdfTaskOptions = {}): Promise<boolean> {
    return this.owner.updateMetadataThroughCommand(this.unit, patch, options)
  }

  undo(): boolean {
    this.owner.assert(this.unit, this.unit.before.at(-1)?.action ?? 'edit')
    return this.owner.commands.executeCommandSync(PDF_COMMANDS.undo, { unitId: this.unit.id })
  }

  redo(): boolean {
    this.owner.assert(this.unit, this.unit.after.at(-1)?.action ?? 'edit')
    return this.owner.commands.executeCommandSync(PDF_COMMANDS.redo, { unitId: this.unit.id })
  }

  save(): PdfSnapshot {
    this.owner.assert(this.unit, 'save')
    return snapshotOfPdfUnit(this.unit)
  }

  async exportPdf(options: PdfExportOptions = {}): Promise<File> {
    return this.owner.exportThroughCommand(this.unit, options)
  }
  /** One native export per pull. Groups contain distinct page IDs in delivery order. */
  splitPdf(groups: readonly (readonly string[])[], options: PdfSplitOptions = {}): AsyncGenerator<File, void, void> {
    return this.owner.splitThroughCommand(this.unit, groups, options)
  }
  downloadAs(format: PdfDownloadFormat, options: PdfDownloadOptions = {}): Promise<File> {
    return this.owner.downloadAsThroughCommand(this.unit, format, options)
  }
  protectPdf(options: PdfProtectionOptions): Promise<File> {
    const { openingPassword, ownerPassword, ...request } = options
    return this.owner.protectionThroughCommand(this.unit, request, { openingPassword, ownerPassword })
  }
  removePdfProtection(options: PdfProtectionOutputOptions = {}): Promise<File> {
    return this.owner.protectionThroughCommand(this.unit, options)
  }

  sanitizePdf(options: PdfSanitizeOptions): Promise<File> {
    return this.owner.sanitizeThroughCommand(this.unit, options)
  }
}

interface CrossPdfReplay {
  readonly images: ReadonlyMap<string, RecordedPdfImage>
  readonly assertCurrent: () => void
}

export class PdfUnits {
  private readonly units = new Map<string, PdfUnit>()
  private readonly opening = new Map<string, AbortController>()
  private readonly thumbnailWorkers = new Map<string, () => Worker>()
  private readonly nativeWorkers = new Map<string, () => Worker>()
  private readonly visibleObjects = new WeakMap<PdfPage, { source: readonly NativePdfContentObject[]; objects: readonly PdfContentObject[] }>()
  private readonly sourceObjectsAfterTextEdits = new WeakMap<readonly PdfTextEdit[], readonly NativePdfContentObject[]>()
  private readonly asyncTargets = new WeakMap<object, { unit: PdfUnit; revision: number; userId: string; assertCurrent?: () => void }>()
  private readonly sequences = new WeakSet<PdfUnit>()
  private readonly recordingWrites = new WeakSet<PdfUnit>()
  private readonly takes = new WeakMap<PdfUnit, PdfRecordingTake>()
  private readonly sources = new WeakMap<PdfRecordingSource, { token: object; target: object; revision: number; targetRevision: number }>()
  private readonly replayTargets = new WeakMap<PdfUnit, object>()
  private readonly crossReplays = new WeakMap<PdfSequenceRequest, CrossPdfReplay>()
  private readonly replayImages = new WeakMap<object, { unit: PdfUnit; pageId: string; record: RecordedPdfImage; check: () => void }>()
  private readonly stepGuards = new WeakMap<PdfUnit, () => void>()
  private readonly recognitionGuards = new WeakMap<PdfOcrOptions, () => void>()
  private readonly formSubmissions = new WeakMap<PdfUnit, Set<string>>()
  private readonly credentials = new WeakMap<PdfUnit, Uint8Array<ArrayBuffer>>()
  private readonly newCredentials = new WeakMap<object, { opening: Uint8Array<ArrayBuffer>; owner: Uint8Array<ArrayBuffer> }>()
  private readonly subscriptions: Disposable[]
  private readonly active: ShallowRef<string | undefined>
  private readonly printing = shallowRef(false)

  readonly commands: OfficeStudio
  readonly workbench = new PdfWorkbenchHosts()

  private renderWorker(id: string, thumbnail: boolean): () => Worker {
    const source = thumbnail && this.commands.pdfThumbnailWorkerURL
    if (!source) return this.nativeWorker(id)
    let factory = this.thumbnailWorkers.get(id)
    if (!factory) {
      // Borrowed workers get one request per listener lease, with no retained source key.
      factory = typeof source === 'string'
        ? createNativePdfWorkerFactory(() => this.commands.createAuxiliaryWorker({ kind: 'pdfNative', unitId: id,
          url: new URL(source), options: { type: 'module', name: 'office-pdf-thumbnail' } }))
        : () => borrowPdfThumbnailWorker(source) ?? this.commands.createAuxiliaryWorker('pdfNative', id)
      this.thumbnailWorkers.set(id, factory)
    }
    return factory
  }

  private nativeWorker(id: string): () => Worker {
    let factory = this.nativeWorkers.get(id)
    if (!factory) {
      factory = createNativePdfWorkerFactory(() => this.commands.createAuxiliaryWorker('pdfNative', id))
      this.nativeWorkers.set(id, factory)
    }
    return factory
  }

  constructor(commands: OfficeStudio) {
    this.commands = commands
    this.active = pdfFocusFor(commands)
    const registerStep = <P extends { unitId: string }, R>(id: PdfSequenceCommand, apply: (input: P) => R) =>
      commands.registerCommand<P, R>(id, input => {
        const unit = this.requireUnit(input.unitId), recording = unit.recording.value
        if (!recording) return apply(input)
        const revision = unit.revision
        let step: PdfSequenceStep | undefined
        try {
          assertPdfControlData(input, true)
          const { unitId, ...params } = input
          if (id === PDF_COMMANDS.cropImage) Reflect.deleteProperty(params, 'revision')
          if (id === PDF_COMMANDS.setFormFieldValue) {
            const targets = unit.fields.filter(field => field.fieldId === Reflect.get(params, 'fieldId'))
            if (!targets.length || targets.some(field => field.password || field.noExport)) throw cancelPdfTask()
          }
          step = pdfSequenceSnapshot({ unitId, steps: [{ id, params }] }).steps[0]
          if (step?.id === PDF_COMMANDS.changePages && step.params.change.type === 'insert') {
            const change = step.params.change
            // A replay at the same index can otherwise inherit the rotation of
            // the previous recording's inserted page instead of its neighbour.
            if (change.inheritFromPageId === undefined && change.width === undefined && change.height === undefined) {
              const adjacent = unit.pages[change.index] ?? unit.pages[change.index - 1]
              if (adjacent) step = { ...step, params: { change: { ...change, inheritFromPageId: adjacent.id } } }
            }
          }
        } catch { /* Unsupported parameters invalidate only a committed recording. */ }
        let result: R | undefined
        if (this.recordingWrites.has(unit)) {
          unit.recording.value = undefined
          return apply(input)
        }
        this.recordingWrites.add(unit)
        try {
          result = apply(input)
          return result
        } finally {
          this.recordingWrites.delete(unit)
          if (unit.recording.value === recording && unit.revision !== revision) {
            if (!step || !result || this.sequences.has(unit) || recording.revision !== revision || unit.revision !== revision + 1
              || recording.user !== commands.currentUserId) unit.recording.value = undefined
            else {
              try { recording.append(step, result) }
              catch { unit.recording.value = undefined }
            }
          }
        }
      })
    const stopIdentity = watch(() => commands.currentUserId, () => {
      for (const unit of this.units.values()) { unit.recording.value = undefined; this.takes.delete(unit) }
    }, { flush: 'sync' })
    this.subscriptions = [
      { dispose: stopIdentity },
      ...Object.values(PDF_WORKBENCH_ACTIONS).map(action =>
        commands.registerCommand(action, (input: unknown) => this.workbench.run(action, input))),
      commands.registerCommand(PDF_COMMANDS.startRecording, ({ unitId }: { unitId: string }) => {
        const unit = this.requireUnit(unitId)
        this.assert(unit, 'copy')
        if (unit.recording.value || this.sequences.has(unit)) return false
        this.takes.delete(unit)
        unit.recording.value = new PdfCommandRecording(unitId, commands.currentUserId, unit.revision,
          unit.pages.map(page => page.id), [...new Set(unit.fields.map(field => field.fieldId))])
        return true
      }),
      commands.registerCommand(PDF_COMMANDS.stopRecording, ({ unitId }: { unitId: string }) => {
        const unit = this.requireUnit(unitId), recording = unit.recording.value
        this.assert(unit, 'copy')
        if (!recording || unit.recording.value !== recording) return false
        unit.recording.value = undefined
        if (recording.user !== commands.currentUserId || recording.revision !== unit.revision) throw cancelPdfTask()
        const steps = recording.finish()
        if (steps.length) this.takes.set(unit, { token: {}, steps: structuredClone(steps), images: recording.images, pages: recording.pages, fields: recording.fields })
        return steps
      }),
      commands.registerCommand(PDF_COMMANDS.cancelRecording, ({ unitId }: { unitId: string }) => {
        const unit = this.requireUnit(unitId)
        if (!unit.recording.value) return false
        unit.recording.value = undefined
        return true
      }),
      commands.registerCommand(PDF_COMMANDS.runSequence, (request: PdfSequenceRequest) => {
        const iterator = this.sequenceSteps(pdfSequenceSnapshot(request), false, this.menuOwners.get(request))
        let next = iterator.next()
        while (!next.done) next = iterator.next()
        return next.value
      }),
      commands.registerCommand(PDF_COMMANDS.runSequenceAsync, async (request: PdfSequenceRequest) => {
        const iterator = this.sequenceSteps(pdfSequenceSnapshot(request), true, this.menuOwners.get(request), this.sequenceSignals.get(request), this.crossReplays.get(request))
        let next = iterator.next()
        while (!next.done) {
          try {
            if (next.value) await next.value
            else await new Promise<void>(resolve => setTimeout(resolve, 0))
            next = iterator.next()
          } catch (error) {
            next = iterator.throw(error)
          }
        }
        return next.value
      }, { asynchronous: true }),
      commands.registerCommand(PDF_COMMANDS.extensionCapabilities, ({ unitId }: { unitId: string }) => this.extensionCapabilities(this.requireUnit(unitId))),
      registerStep(PDF_COMMANDS.changePages, ({ unitId, change }: { unitId: string; change: PdfPageChange }) => this.change(unitId, change)),
      registerStep(PDF_COMMANDS.pageNumbers, ({ unitId, change }: { unitId: string; change: PdfPageNumberChange }) =>
        this.changePageNumbers(this.requireUnit(unitId), change)),
      commands.registerCommand(PDF_COMMANDS.changePageFrame, ({ unitId, change, options }:
        { unitId: string; change: PdfPageFrameChange; options?: NativePdfTaskOptions }) =>
        this.changePageFrame(this.requireUnit(unitId), change, options ?? {}), { asynchronous: true }),
      commands.registerCommand(PDF_COMMANDS.updateMetadata, ({ unitId, patch, options }:
        { unitId: string; patch: PdfMetadataPatch; options?: NativePdfTaskOptions }) =>
        this.updateMetadata(this.requireUnit(unitId), patch, options ?? {}), { asynchronous: true }),
      commands.registerCommand(PDF_COMMANDS.editOutline, ({ unitId, changes, options }:
        { unitId: string; changes: readonly PdfOutlineChange[]; options?: NativePdfTaskOptions }) =>
        this.editOutline(this.requireUnit(unitId), changes, options ?? {}), { asynchronous: true }),
      commands.registerCommand(PDF_COMMANDS.applyRedactions, ({ unitId, selections, options }:
        { unitId: string; selections: readonly PdfRedactionSelection[]; options?: NativePdfTaskOptions }) =>
        this.applyRedactions(this.requireUnit(unitId), selections, options ?? {}), { asynchronous: true }),
      commands.registerCommand(PDF_COMMANDS.applyOcr, ({ unitId, selections, options }:
        { unitId: string; selections: readonly PdfOcrSelection[]; options?: NativePdfTaskOptions }) =>
        this.applyOcr(this.requireUnit(unitId), selections, options ?? {}), { asynchronous: true }),
      commands.registerCommand(PDF_COMMANDS.recognizeText, ({ unitId, options }:
        { unitId: string; options?: PdfOcrOptions }) =>
        this.recognizeText(this.requireUnit(unitId), options ?? {}), { asynchronous: true }),
      commands.registerCommand(PDF_COMMANDS.exportEditableOcr, ({ unitId, options }:
        { unitId: string; options?: PdfEditableOcrOptions }) =>
        this.exportEditableOcr(this.requireUnit(unitId), snapshotPdfOutputOptions(options ?? {})), { asynchronous: true }),
      commands.registerCommand(PDF_COMMANDS.undo, ({ unitId }: { unitId: string }) => this.travel(unitId, 'undo')),
      commands.registerCommand(PDF_COMMANDS.redo, ({ unitId }: { unitId: string }) => this.travel(unitId, 'redo')),
      commands.registerCommand(PDF_COMMANDS.export, ({ unitId, options }: { unitId: string; options?: PdfExportOptions }) =>
        this.exportUnit(this.requireUnit(unitId), snapshotPdfOutputOptions(options ?? {})), { asynchronous: true }),
      commands.registerCommand(PDF_COMMANDS.downloadAs, (params:
        { unitId: string; format: PdfDownloadFormat; options?: PdfDownloadOptions }) =>
        this.downloadAs(this.requireUnit(params.unitId), params.format, snapshotPdfOutputOptions(params.options ?? {}), this.menuOwners.get(params)), { asynchronous: true }),
      commands.registerCommand(PDF_COMMANDS.sanitize, ({ unitId, options }: { unitId: string; options?: PdfSanitizeOptions }) =>
        this.sanitizeUnit(this.requireUnit(unitId), snapshotPdfOutputOptions(options ?? {})), { asynchronous: true }),
      commands.registerCommand(PDF_COMMANDS.signCopy, ({ unitId, options }: { unitId: string; options?: PdfSignOptions }) =>
        this.signCopy(this.requireUnit(unitId), snapshotPdfOutputOptions(options ?? {})), { asynchronous: true }),
      commands.registerCommand(PDF_COMMANDS.inspectSignatures, ({ unitId, options }:
        { unitId: string; options?: NativePdfTaskOptions }) =>
        this.inspectSignatures(this.requireUnit(unitId), options ?? {}), { asynchronous: true }),
      commands.registerCommand(PDF_COMMANDS.protect, (params: { unitId: string; options: PdfProtectionOutputOptions & PdfFilePermissionSettings }) => {
        const secrets = this.newCredentials.get(params)
        if (!secrets) throw new TypeError('PDF protection requires credentials.')
        return this.protectionOutput(this.requireUnit(params.unitId), snapshotPdfOutputOptions(params.options ?? {}), secrets)
      }, { asynchronous: true }),
      commands.registerCommand(PDF_COMMANDS.removeProtection, ({ unitId, options }: { unitId: string; options?: PdfProtectionOutputOptions }) =>
        this.protectionOutput(this.requireUnit(unitId), snapshotPdfOutputOptions(options ?? {})), { asynchronous: true }),
      commands.registerCommand(PDF_COMMANDS.print, (params: { unitId: string; options?: PdfPrintOptions }) => {
        if (this.isPrinting()) return false
        const unit = this.requireUnit(params.unitId), options = params.options ?? {}
        if (!this.asyncTargets.has(params)) this.prepareOutput(unit, 'print', options.signal)
        return this.printUnit(unit, snapshotPdfOutputOptions(options), this.menuOwners.get(params))
      }, { asynchronous: true }),
      commands.registerCommand(PDF_COMMANDS.search, ({ unitId, query, options }: { unitId: string; query: string; options?: PdfSearchOptions }) =>
        this.searchUnit(this.requireUnit(unitId), query, options ?? {}), { asynchronous: true }),
      commands.registerCommand(PDF_COMMANDS.replaceText, ({ unitId, query, replacement, options }:
        { unitId: string; query: string; replacement: string; options?: PdfReplaceOptions }) =>
        this.replaceUnit(this.requireUnit(unitId), query, replacement, options ?? {}), { asynchronous: true }),
      commands.registerCommand(PDF_COMMANDS.appendPages, ({ unitId, files, options }:
        { unitId: string; files: File | readonly File[]; options?: PdfAppendOptions }) =>
        this.appendUnit(this.requireUnit(unitId), files, options ?? {}), { asynchronous: true }),
      commands.registerCommand(PDF_COMMANDS.copyPage, (params: unknown) => {
        const request = pdfPageCopyCommandParts(params)
        return this.copyPage(this.requireUnit(request.unitId), request.pageId, request.options, request.assertCurrent)
      }, { asynchronous: true }),
      commands.registerCommand(PDF_COMMANDS.readText, ({ unitId, pageId, options }: { unitId: string; pageId: string; options?: NativePdfTaskOptions }) =>
        this.readText(this.requireUnit(unitId), pageId, options ?? {}), { asynchronous: true }),
      commands.registerCommand(PDF_COMMANDS.paintedBounds, ({ unitId, pageId, options }: {
        unitId: string; pageId: string; options?: NativePdfTaskOptions
      }) => this.measurePagePaint(this.requireUnit(unitId), pageId, options ?? {}), { asynchronous: true }),
      commands.registerCommand(PDF_COMMANDS.layoutContent, ({ unitId, pageId, objectId, options }: {
        unitId: string; pageId: string; objectId: string; options?: PdfContentLayoutOptions
      }) => this.layoutContent(this.requireUnit(unitId), pageId, objectId, options ?? {}), { asynchronous: true }),
      commands.registerCommand(PDF_COMMANDS.layoutContentAutoFit, ({ unitId, pageId, objectId, options }: {
        unitId: string; pageId: string; objectId: string; options?: PdfContentAutoFitOptions
      }) => this.layoutContent(this.requireUnit(unitId), pageId, objectId, options ?? {}, 'resizeShape'), { asynchronous: true }),
      commands.registerCommand(PDF_COMMANDS.followLink, ({ unitId, pageId, linkId }: { unitId: string; pageId: string; linkId: string }) =>
        this.links(this.requireUnit(unitId), pageId).find(link => link.id === linkId)?.target ?? null),
      registerStep(PDF_COMMANDS.addLink, ({ unitId, pageId, rectangle, target }:
        { unitId: string; pageId: string; rectangle: PdfRectangle; target: PdfLinkAction }) =>
        this.addLink(this.requireUnit(unitId), pageId, rectangle, target)),
      registerStep(PDF_COMMANDS.removeLink, ({ unitId, pageId, linkId }: { unitId: string; pageId: string; linkId: string }) =>
        this.removeLink(this.requireUnit(unitId), pageId, linkId)),
      registerStep(PDF_COMMANDS.updateLink, ({ unitId, pageId, linkId, target, position }:
        { unitId: string; pageId: string; linkId: string; target?: PdfLinkAction; position?: Pick<PdfRectangle, 'x' | 'y'> }) =>
        this.updateLink(this.requireUnit(unitId), pageId, linkId, target, position)),
      registerStep(PDF_COMMANDS.addAnnotation, (params:
        { unitId: string; pageId: string; input: PdfAnnotationInput; insertion?: PdfContentObjectInsertion }) => {
        const unit = this.requireUnit(params.unitId)
        return this.addAnnotation(unit, params.pageId, params.input, params.insertion, this.takeRecordedImage(params, unit))
      }),
      registerStep(PDF_COMMANDS.updateAnnotation, ({ unitId, pageId, id, patch }:
        { unitId: string; pageId: string; id: string; patch: Partial<PdfAnnotationInput> }) =>
        this.updateAnnotation(this.requireUnit(unitId), pageId, id, patch)),
      registerStep(PDF_COMMANDS.moveElement, ({ unitId, pageId, layer, id, index }:
        { unitId: string; pageId: string; layer: PdfElementLayer; id: string; index: number }) =>
        this.moveElement(this.requireUnit(unitId), pageId, layer, id, index)),
      registerStep(PDF_COMMANDS.moveAnnotation, ({ unitId, pageId, id, index }:
        { unitId: string; pageId: string; id: string; index: number }) =>
        this.moveAnnotation(this.requireUnit(unitId), pageId, id, index)),
      registerStep(PDF_COMMANDS.removeAnnotation, ({ unitId, pageId, id }:
        { unitId: string; pageId: string; id: string }) =>
        this.removeAnnotation(this.requireUnit(unitId), pageId, id)),
      registerStep(PDF_COMMANDS.clearInk, ({ unitId, pageId }: { unitId: string; pageId: string }) =>
        this.clearInk(this.requireUnit(unitId), pageId)),
      registerStep(PDF_COMMANDS.setFormFieldValue, ({ unitId, fieldId, value }:
        { unitId: string; fieldId: string; value: PdfFormValue }) =>
        this.changeFormValues(this.requireUnit(unitId), new Map([[fieldId, { fieldId, value }]]))),
      commands.registerCommand(PDF_COMMANDS.submitForm, ({ unitId, actionId, options }:
        { unitId: string; actionId: string; options?: PdfSubmitFormOptions }) =>
        this.submitForm(this.requireUnit(unitId), actionId, options), { asynchronous: true }),
      registerStep(PDF_COMMANDS.resetFormFields, ({ unitId, fieldIds, actionId }:
        { unitId: string; fieldIds?: readonly string[]; actionId?: string }) => {
        const unit = this.requireUnit(unitId)
        if (actionId === undefined) return this.resetFormValues(unit, fieldIds, 'default')
        if (fieldIds !== undefined || typeof actionId !== 'string' || !actionId) return false
        const selected = this.resetActionTargets(unit, actionId)
        return selected.length > 0 && this.resetFormValues(unit, selected, 'default', true)
      }),
      registerStep(PDF_COMMANDS.clearFormFields, ({ unitId, fieldIds }:
        { unitId: string; fieldIds?: readonly string[] }) => this.resetFormValues(this.requireUnit(unitId), fieldIds, 'empty')),
      commands.registerCommand(PDF_COMMANDS.designFormFields, ({ unitId, change, options }:
        { unitId: string; change: PdfFormDesignChange; options?: NativePdfTaskOptions }) =>
        this.designFormFields(this.requireUnit(unitId), change, options ?? {}), { asynchronous: true }),
      registerStep(PDF_COMMANDS.addContentObject, (params:
        { unitId: string; pageId: string; input: PdfContentObjectInput; insertion?: PdfContentObjectInsertion }) => {
        const unit = this.requireUnit(params.unitId)
        return this.addContentObject(unit, params.pageId, params.input, params.insertion, this.takeRecordedImage(params, unit))
      }),
      commands.registerCommand(PDF_COMMANDS.copyContentObjects, ({ unitId, pageId, ids, options }:
        { unitId: string; pageId: string; ids: readonly string[]; options?: NativePdfTaskOptions }) =>
        this.copyContentObjects(this.requireUnit(unitId), pageId, ids, options), { asynchronous: true }),
      commands.registerCommand(PDF_COMMANDS.pasteContentObjects, ({ unitId, pageId, data, options }:
        { unitId: string; pageId: string; data: readonly PdfObjectClipboardData[]; options?: NativePdfTaskOptions }) =>
        this.pasteContentObjects(this.requireUnit(unitId), pageId, data, options), { asynchronous: true }),
      commands.registerCommand(PDF_COMMANDS.removeContentObjects, ({ unitId, pageId, ids }:
        { unitId: string; pageId: string; ids: readonly string[] }) =>
        this.removeContentObjects(this.requireUnit(unitId), pageId, ids)),
      commands.registerCommand(PDF_COMMANDS.updateContentObjects, ({ unitId, pageId, updates }:
        { unitId: string; pageId: string; updates: readonly { id: string; patch: Partial<PdfContentObjectInput> }[] }) =>
        this.updateContentObjects(this.requireUnit(unitId), pageId, updates)),
      commands.registerCommand(PDF_COMMANDS.copyContentObject, ({ unitId, pageId, id, options }:
        { unitId: string; pageId: string; id: string; options?: NativePdfTaskOptions }) =>
        this.copyContentObject(this.requireUnit(unitId), pageId, id, options), { asynchronous: true }),
      commands.registerCommand(PDF_COMMANDS.pasteContentObject, ({ unitId, pageId, data, options }:
        { unitId: string; pageId: string; data: PdfObjectClipboardData; options?: NativePdfTaskOptions }) =>
        this.pasteContentObject(this.requireUnit(unitId), pageId, data, options), { asynchronous: true }),
      registerStep(PDF_COMMANDS.updateContentObject, (params:
        { unitId: string; pageId: string; id: string; patch: Partial<PdfContentObjectInput>; replacementAssetId?: string }) => {
        const { unitId, pageId, id, patch, replacementAssetId } = params
        const unit = this.requireUnit(unitId)
        if (replacementAssetId === undefined) return this.updateContentObject(unit, pageId, id, patch)
        const replay = this.replayImages.get(params)
        this.replayImages.delete(params)
        if (!replay || replay.unit !== unit || replay.pageId !== pageId || replay.record.kind !== 'replacement'
          || replay.record.asset.id !== replacementAssetId || patch.image?.assetId !== replacementAssetId
          || Object.keys(patch).length !== 1) throw cancelPdfTask()
        replay.check()
        return this.updateContentObject(unit, pageId, id, patch, replay.check, replay.record)
      }),
      registerStep(PDF_COMMANDS.cropImage, (params: PdfImageCropCommandParams) => {
        const unit = this.requireUnit(params.unitId)
        this.assert(unit, 'edit')
        const page = unit.pages.find(candidate => candidate.id === params.pageId)
        if (!page || params.revision !== undefined && unit.revision !== params.revision
          || this.commands.getCommandDisabledReasons(PDF_COMMANDS.updateContentObject, unit.id).length) return false
        const image = this.contentObjects(unit, page.id).find(object => object.id === params.objectId)
        if (!image?.image || image.locked || image.image.assetId !== params.assetId) return false
        const patch = pdfImageCropPatch(page, image, params.crop)
        const revision = unit.revision, user = this.commands.currentUserId
        const check = () => {
          this.asyncTargets.get(params)?.assertCurrent?.()
          if (unit.revision !== revision || user !== this.commands.currentUserId || !unit.pages.includes(page)
            || this.commands.getCommandDisabledReasons(PDF_COMMANDS.cropImage, unit.id).length
            || this.commands.getCommandDisabledReasons(PDF_COMMANDS.updateContentObject, unit.id).length) throw cancelPdfTask()
        }
        check()
        return !patch || this.updateContentObject(unit, page.id, image.id, patch, check)
      }),
      registerStep(PDF_COMMANDS.removeContentObject, ({ unitId, pageId, id }:
        { unitId: string; pageId: string; id: string }) => this.removeContentObject(this.requireUnit(unitId), pageId, id)),
      registerStep(PDF_COMMANDS.moveContentObject, ({ unitId, pageId, id, index }:
        { unitId: string; pageId: string; id: string; index: number }) => this.moveContentObject(this.requireUnit(unitId), pageId, id, index)),
      commands.registerCommand(PDF_COMMANDS.addImage, ({ unitId, pageId, file, bounds, options }:
        PdfImageInsertCommandParams) =>
        this.changeImage(this.requireUnit(unitId), { pageId, file, bounds, options }), { asynchronous: true }),
      commands.registerCommand(PDF_COMMANDS.addImageStamp, ({ unitId, pageId, file, bounds, options }: PdfImageStampCommandParams) =>
        this.changeImage(this.requireUnit(unitId), { pageId, file, bounds, imageStamp: true, options }), { asynchronous: true }),
      commands.registerCommand(PDF_COMMANDS.addVisualSignature, ({ unitId, pageId, file, bounds, visualSignature, options }:
        { unitId: string; pageId: string; file: Blob; bounds: PdfAnnotationBounds; visualSignature: PdfVisualSignatureMethod; options?: NativePdfTaskOptions }) => {
        if (!['drawn', 'typed', 'image'].includes(visualSignature)) throw new TypeError('Invalid PDF visual signature method.')
        return this.changeImage(this.requireUnit(unitId), { pageId, file, bounds, visualSignature, options })
      }, { asynchronous: true }),
      commands.registerCommand(PDF_COMMANDS.replaceImage, ({ unitId, id, pageId, file, options }: { unitId: string } & PdfImageCommand & { id: string }) =>
        this.changeImage(this.requireUnit(unitId), { pageId, id, file, options }), { asynchronous: true }),
      commands.events.addEvent('ContentReadPermissionChanged', ({ unitId }) => {
        const unit = this.units.get(unitId)
        if (unit) this.permissionChanged(unit)
      }),
    ]
  }

  get(id?: string): FPdf | null {
    const unit = this.units.get(id ?? this.active.value ?? '')
    if (!unit) return null
    this.assert(unit, 'view')
    return new FPdf(this, unit)
  }

  create(options: PdfCreateOptions = {}): FPdf {
    const id = this.availableId(options.id)
    const geometry = { width: options.width ?? DEFAULT_WIDTH, height: options.height ?? DEFAULT_HEIGHT, rotation: 0 as const }
    this.validateBlank(geometry)
    return this.adopt(id, nameValue(options.name ?? 'PDF'), null, [{ ...geometry, id: 'page-1', sourceIndex: null }], options.makeCurrent)
  }

  async open(file: File, options: PdfOpenOptions = {}): Promise<FPdf> {
    if (!(file instanceof Blob) || typeof file.name !== 'string') throw new TypeError('Expected a PDF file.')
    const id = this.availableId(options.id)
    const name = nameValue(options.name ?? file.name)
    const inspection = await this.inspect(id, file, options)
    return this.adopt(id, name, file, inspection.pages, options.makeCurrent, undefined, inspection, undefined, options.password)
  }

  async importSnapshot(source: File | string, options: PdfOpenOptions = {}): Promise<PdfSnapshot> {
    const id = this.availableId(options.id)
    const userId = this.commands.currentUserId
    const controller = new AbortController()
    const signal = options.signal ? AbortSignal.any([options.signal, controller.signal]) : controller.signal
    const check = () => {
      signal.throwIfAborted()
      this.commands.assertContentReadAllowed(id)
      if (this.commands.currentUserId !== userId) throw cancelPdfTask()
    }
    this.opening.set(id, controller)
    const timeout = setTimeout(() => controller.abort(new DOMException('PDF import timed out.', 'TimeoutError')), 60_000)
    try {
      check()
      let file: File
      if (typeof source === 'string') {
        const { budget } = createWasmTaskControl('parse', 'pdf-url-import', id, 0, options.budget)
        const limit = Math.min(budget.maxInputBytes, Math.floor(budget.maxWorkingBytes / 6))
        file = pdfFileFromRemoteSource(await readPdfRemoteSource(source, limit, signal, check))
      } else {
        if (!(source instanceof File)) throw new TypeError('Expected a PDF file or URL.')
        file = source
      }
      check()
      const { pages } = await this.inspect(id, file, { ...options, signal }, controller)
      check()
      return { version: 1, id, name: nameValue(options.name ?? file.name), source: file, pages: adoptPages(pages) }
    } finally {
      clearTimeout(timeout)
      if (this.opening.get(id) === controller) this.opening.delete(id)
    }
  }

  async appendSource(source: File | string, unitId?: string, options: PdfAppendOptions = {}): Promise<boolean> {
    const unit = this.units.get(unitId ?? this.active.value ?? '')
    if (!unit) return false
    const request = { ...options, budget: options.budget && { ...options.budget } }
    const index = request.index ?? unit.pages.length
    if (!Number.isSafeInteger(index) || index < 0 || index > unit.pages.length) throw new RangeError('Invalid PDF page insertion position.')
    try {
      this.assert(unit, 'assemble')
      this.assertCommandAvailable(PDF_COMMANDS.appendPages, unit.id)
      let file: File
      if (typeof source === 'string') {
        const remote = await this.readRemoteAppendSource(unit, source, request)
        remote.assertCurrent()
        file = pdfFileFromRemoteSource(remote)
      } else file = source
      if (!(file instanceof File) || !file.size) return false
      this.prepareOutput(unit, 'assemble', request.signal)
      this.assertCommandAvailable(PDF_COMMANDS.appendPages, unit.id)
      return (await this.appendThroughCommand(unit, file, request)).pageIds.length > 0
    } catch (reason) {
      if (reason instanceof DOMException && reason.name === 'AbortError') return false
      throw reason
    }
  }

  async insertRemoteImageThroughCommand(unit: PdfUnit, pageId: string, source: string, bounds: PdfAnnotationBounds | undefined,
    options: PdfImageInsertOptions): Promise<string | boolean | null> {
    this.assert(unit, 'edit')
    if (!unit.pages.some(page => page.id === pageId)) throw new RangeError('PDF image page not found.')
    const request: PdfImageInsertOptions = { ...options, budget: options.budget && { ...options.budget },
      crop: options.crop && ('left' in options.crop ? { ...options.crop } : [...options.crop] as const) }
    const placement: PdfAnnotationBounds | undefined = bounds && [bounds[0], bounds[1], bounds[2], bounds[3]]
    return this.imageFromSource(unit, pageId, source, request, { bounds: placement })
  }

  async replaceRemoteImageThroughCommand(unit: PdfUnit, pageId: string, id: string, source: string,
    options: PdfImageSourceOptions): Promise<boolean> {
    this.assert(unit, 'edit')
    if (!this.contentObjects(unit, pageId).some(item => item.id === id && item.image && !item.locked)) return false
    const settings = { ...options, budget: options.budget && { ...options.budget } }
    return !!await this.imageFromSource(unit, pageId, source, settings, { id })
  }

  private async imageFromSource(unit: PdfUnit, pageId: string, source: string, options: PdfImageInsertOptions,
    target: { id: string } | { bounds?: PdfAnnotationBounds }): Promise<string | boolean> {
    const command = 'id' in target ? PDF_COMMANDS.replaceImage : PDF_COMMANDS.addImage
    const revision = unit.revision, userId = this.commands.currentUserId
    const controller = new AbortController()
    const signal = options.signal ? AbortSignal.any([options.signal, controller.signal]) : controller.signal
    const current = () => {
      signal.throwIfAborted()
      this.assert(unit, 'edit')
      this.assertCommandAvailable(command, unit.id)
      if (unit.revision !== revision || this.commands.currentUserId !== userId) throw cancelPdfTask()
    }
    current()
    const { budget } = createWasmTaskControl('parse', 'pdf-remote-source', unit.id, revision, options.budget)
    const limit = Math.min(budget.maxInputBytes, Math.floor(budget.maxWorkingBytes / 6), MAX_PDF_IMAGE_BYTES)
    if (source.length > Math.ceil(limit / 3) * 4 + 64 && (options.imageSourceType === 'BASE64' || /^data:/i.test(source))) {
      throw new RangeError('Oversized PDF image data URL.')
    }
    // Preserve explicit relative paths accepted by the original browser Facade.
    const relative = /^(?:\.\.?\/|\/(?!\/))/.test(source) && /[.?#]/.test(source)
    const imageSourceType = pdfImageSourceType(source, options.imageSourceType ?? (relative ? 'URL' : undefined))
    const timeout = setTimeout(() => controller.abort(new DOMException('PDF source timed out.', 'TimeoutError')), 60_000)
    unit.tasks.add(controller)
    let release: Disposable | undefined
    try {
      let file: Blob
      if (imageSourceType === 'UUID') {
        if (!contentObjectId(source)) throw new TypeError('Invalid PDF image resource ID.')
        const services = officePluginsFor(this.commands), key = OFFICE_PLATFORM_SERVICES.pdfImageResolver
        const resolver = services.findService(key)
        if (!resolver) throw new Error('PDF image UUID requires a registered PDF image resolver.')
        release = services.onServiceChanged(key, () => controller.abort(cancelPdfTask()))
        file = await resolvePdfImage(resolver, { unitId: unit.id, pageId, source, signal, maxBytes: limit })
      } else if (imageSourceType === 'BASE64') {
        file = await readPdfBase64Image(source, limit, signal)
      } else {
        const data = await readPdfRemoteSource(source, limit, signal, current)
        file = new Blob([data.bytes], { type: data.type })
      }
      current()
      if (!(file instanceof Blob) || !file.size || file.size > limit) throw new RangeError('Invalid PDF image byte length.')
      clearTimeout(timeout)
      unit.tasks.delete(controller)
      // Retain the provider's cancellation signal through native inspection and publication.
      return await this.imageThroughCommand(unit, { ...target, pageId, file, options: { ...options, imageSourceType, signal } })
    } finally {
      release?.dispose()
      clearTimeout(timeout)
      unit.tasks.delete(controller)
    }
  }

  private async readRemoteAppendSource(unit: PdfUnit, source: string, options: NativePdfTaskOptions) {
    const revision = unit.revision, userId = this.commands.currentUserId
    const controller = new AbortController()
    const signal = options.signal ? AbortSignal.any([options.signal, controller.signal]) : controller.signal
    const current = () => {
      signal.throwIfAborted()
      this.assert(unit, 'assemble')
      this.assertCommandAvailable(PDF_COMMANDS.appendPages, unit.id)
      if (unit.revision !== revision || this.commands.currentUserId !== userId) throw cancelPdfTask()
    }
    const { budget } = createWasmTaskControl('export', 'pdf-remote-source', unit.id, revision, options.budget)
    const limit = Math.min(budget.maxInputBytes, Math.floor(budget.maxWorkingBytes / 6))
    const timeout = setTimeout(() => controller.abort(new DOMException('PDF source timed out.', 'TimeoutError')), 60_000)
    unit.tasks.add(controller)
    try {
      current()
      const data = await readPdfRemoteSource(source, limit, signal, current)
      current()
      return { ...data, assertCurrent: current }
    } finally {
      clearTimeout(timeout)
      unit.tasks.delete(controller)
    }
  }

  async exportSnapshot(snapshot: PdfSnapshot, options: PdfExportOptions = {}): Promise<File> {
    return this.exportSnapshotFile(snapshot, options)
  }

  exportConfirmedSnapshot(snapshot: PdfSnapshot, options: PdfExportOptions & { password?: string }, sameBinding = false): Promise<File> {
    return this.exportSnapshotFile(snapshot, options, sameBinding ? 'bound' : 'external')
  }

  private async exportSnapshotFile(snapshot: PdfSnapshot, options: PdfExportOptions & { password?: string }, confirmed?: 'bound' | 'external'): Promise<File> {
    if (!snapshot || typeof snapshot !== 'object') throw new TypeError('Invalid PDF snapshot.')
    const sourceId = idValue(snapshot.id)
    const live = this.units.get(sourceId)
    const revision = live?.revision, userId = this.commands.currentUserId
    const check = () => {
      options.signal?.throwIfAborted()
      this.assertCommandAvailable(PDF_COMMANDS.export, sourceId)
      if (live) this.assert(live, pdfOutputCapability(options))
      else {
        this.commands.assertContentReadAllowed(sourceId)
        this.commands.assertRegisteredOutputPermission(sourceId, 'export')
      }
      if (userId !== this.commands.currentUserId || !confirmed && live?.revision !== revision
        || this.units.get(sourceId) !== live) throw cancelPdfTask()
    }
    check()
    // Confirmed snapshots may come from another server with the same unit id.
    const credential = confirmed !== 'external' && live && this.credentials.get(live)
    const password = options.password ?? (credential ? new TextDecoder().decode(credential) : undefined)
    const transient = await this.restore(snapshot, { ...options, password, id: this.availableId(), makeCurrent: false })
    try {
      check()
      const result = await transient.exportPdf(options)
      check()
      return result
    } finally { this.close(transient.getId()) }
  }

  async restore(snapshot: PdfSnapshot, options: PdfOpenOptions = {}): Promise<FPdf> {
    options.signal?.throwIfAborted()
    if (snapshot.version !== 1 || !Array.isArray(snapshot.pages) || snapshot.pages.length < 1 || snapshot.pages.length > 4000
      || (snapshot.source !== null && !(snapshot.source instanceof Blob))) throw new TypeError('Invalid PDF snapshot.')
    const id = this.availableId(options.id ?? snapshot.id)
    const name = nameValue(options.name ?? snapshot.name)
    let linksCount = 0
    const sourcePages: readonly PdfPage[] = snapshot.pages
    let pages: PdfPage[] = sourcePages.map(({ id, sourceIndex, width, height, rotation, blankFrameSourceIndex, links, removedLinks, annotations, removedAnnotations, annotationOrder, elementStack, textEdits, textEditsBeforeObjects, formValues, contentObjects, sourceContentObjectIds }) => {
      if ((links !== undefined && (!Array.isArray(links) || links.length > MAX_AUTHORED_LINKS))
        || (removedLinks !== undefined && (!Array.isArray(removedLinks) || removedLinks.length > MAX_AUTHORED_LINKS))) {
        throw new TypeError('Invalid PDF snapshot link list.')
      }
      linksCount += (links?.length ?? 0) + (removedLinks?.length ?? 0)
      if (linksCount > MAX_AUTHORED_LINKS) throw new RangeError('PDF snapshot link limit exceeded.')
      const authored = links?.map((link: PdfAuthoredLink) => {
        if (!link || typeof link.id !== 'string'
          || !/^(?:office-link-\d+|link-\d+-\d+|native-link-\d+-\d+(?:-\d+)?)$/.test(link.id) || link.id.length > 256
          || link.preserveSourceTarget !== undefined && link.preserveSourceTarget !== true
          || !isPdfLinkBounds(link.bounds)) throw new TypeError('Invalid PDF snapshot link.')
        return Object.freeze({ id: link.id, bounds: Object.freeze([...link.bounds]) as PdfAuthoredLink['bounds'],
          ...(link.preserveSourceTarget === true && { preserveSourceTarget: true as const }),
          target: normalizePdfLinkTarget(link.target) })
      })
      if (authored && new Set(authored.map(link => link.id)).size !== authored.length) throw new TypeError('Duplicate PDF snapshot link.')
      if (removedLinks?.some(link => typeof link !== 'string' || !link || link.length > 256)
        || removedLinks && new Set(removedLinks).size !== removedLinks.length) throw new TypeError('Invalid removed PDF link.')
      if (annotations !== undefined && (!Array.isArray(annotations) || annotations.length > MAX_PAGE_ANNOTATION_EDITS)
        || elementStack !== undefined && (typeof elementStack !== 'string' || !elementStack.includes('AC') || elementStack.length > MAX_PAGE_CONTENT_OBJECTS + MAX_PAGE_ANNOTATION_EDITS)
        || annotationOrder !== undefined && (!Array.isArray(annotationOrder) || annotationOrder.length > MAX_PAGE_ANNOTATION_EDITS
          || annotationOrder.some(id => !validAnnotationId(id)) || new Set(annotationOrder).size !== annotationOrder.length)
        || removedAnnotations !== undefined && (!Array.isArray(removedAnnotations) || removedAnnotations.length > MAX_PAGE_ANNOTATION_EDITS
          || removedAnnotations.some(id => !validAnnotationId(id)) || new Set(removedAnnotations).size !== removedAnnotations.length)) {
        throw new TypeError('Invalid PDF snapshot annotation list.')
      }
      const authoredAnnotations = annotations?.map((annotation: PdfAuthoredAnnotation) => {
        if (!annotation || !validAnnotationId(annotation.id) || ![0, 90, 180, 270].includes(annotation.rotation)) {
          throw new TypeError('Invalid PDF snapshot annotation.')
        }
        return Object.freeze({ ...normalizeAnnotation(annotation), id: annotation.id, rotation: annotation.rotation })
      })
      if (authoredAnnotations && new Set(authoredAnnotations.map(annotation => annotation.id)).size !== authoredAnnotations.length) {
        throw new TypeError('Duplicate PDF snapshot annotation.')
      }
      if (textEdits !== undefined && (!Array.isArray(textEdits) || textEdits.length > 128)) {
        throw new TypeError('Invalid PDF snapshot replacements.')
      }
      const replacements = textEdits === undefined ? undefined : Array.from(textEdits, edit => {
        const normalized = normalizePdfTextEdit(edit)
        if (normalized.expectedCount === undefined) throw new TypeError('Invalid PDF snapshot replacements.')
        return normalized
      })
      if (formValues !== undefined && (!Array.isArray(formValues) || formValues.length > 1024 || sourceIndex === null && formValues.length > 0)) {
        throw new TypeError('Invalid PDF snapshot form values.')
      }
      const fields = formValues?.map((field: PdfFormValueSpec) => {
        if (!field || !validPdfFieldId(field.fieldId) || field.reset !== undefined && typeof field.reset !== 'boolean') {
          throw new TypeError('Invalid PDF snapshot field identifier.')
        }
        return Object.freeze({ fieldId: field.fieldId, value: normalizePdfFormValue(field.value), ...(field.reset ? { reset: true } : {}) })
      })
      if (fields && new Set(fields.map(field => field.fieldId)).size !== fields.length) throw new TypeError('Duplicate PDF snapshot field.')
      if (contentObjects !== undefined && (!Array.isArray(contentObjects) || contentObjects.length > MAX_PAGE_CONTENT_OBJECTS)) {
        throw new TypeError('Invalid PDF snapshot content objects.')
      }
      if (sourceContentObjectIds !== undefined && (!Array.isArray(sourceContentObjectIds) || sourceContentObjectIds.length > MAX_PAGE_CONTENT_OBJECTS
        || !sourceContentObjectIds.every(contentObjectId) || new Set(sourceContentObjectIds).size !== sourceContentObjectIds.length)) {
        throw new TypeError('Invalid PDF snapshot source content identities.')
      }
      const authoredObjects = contentObjects?.map((object: PdfContentObject) => {
        if (!object || !contentObjectId(object.id) || ![0, 90, 180, 270].includes(object.basisRotation)) {
          throw new TypeError('Invalid PDF snapshot content object.')
        }
        return Object.freeze({ ...normalizeContentObject(object), id: object.id, basisRotation: object.basisRotation })
      })
      if (authoredObjects && new Set(authoredObjects.map(object => object.id)).size !== authoredObjects.length) {
        throw new TypeError('Duplicate PDF snapshot content object.')
      }
      return { id: idValue(id), sourceIndex, width, height, rotation,
        ...(blankFrameSourceIndex !== undefined ? { blankFrameSourceIndex } : {}),
        ...(authored?.length ? { links: Object.freeze(authored) } : {}),
        ...(removedLinks?.length ? { removedLinks: Object.freeze([...removedLinks]) } : {}),
        ...(authoredAnnotations?.length ? { annotations: Object.freeze(authoredAnnotations) } : {}),
        ...(elementStack && { elementStack }),
        ...(annotationOrder?.length ? { annotationOrder: Object.freeze([...annotationOrder]) } : {}),
        ...(removedAnnotations?.length ? { removedAnnotations: Object.freeze([...removedAnnotations]) } : {}),
        ...(replacements?.length ? { textEdits: Object.freeze(replacements) } : {}),
        ...(textEditsBeforeObjects === undefined ? {} : { textEditsBeforeObjects }),
        ...(fields?.length ? { formValues: Object.freeze(fields) } : {}),
        ...(authoredObjects ? { contentObjects: Object.freeze(authoredObjects) } : {}),
        ...(sourceContentObjectIds === undefined ? {} : { sourceContentObjectIds: Object.freeze([...sourceContentObjectIds]) }) }
    })
    validateAnnotationEdits(pages)
    validatePdfTextEdits(pages)
    validateContentObjectEdits(pages)
    const overrides = pdfFormOverrides(pages)
    // The no-op move checks the durable page-plan schema before any source I/O.
    changePdfPages(pages, { type: 'move', pageId: pages[0]!.id, index: 0 })
    const source = snapshot.source
    const assets = new Map<string, PdfContentImageAsset>()
    if (snapshot.imageAssets !== undefined) {
      if (!Array.isArray(snapshot.imageAssets) || snapshot.imageAssets.length > MAX_PDF_IMAGE_ASSETS) throw new TypeError('Invalid PDF image resource list.')
      let bytes = 0
      for (const asset of snapshot.imageAssets) {
        if (!asset || !contentObjectId(asset.id) || assets.has(asset.id) || !isPdfContentImageFormat(asset.format)
          || !(asset.blob instanceof Blob) || !asset.blob.size) throw new TypeError('Invalid PDF image resource.')
        bytes += asset.blob.size
        if (bytes > MAX_PDF_IMAGE_BYTES) throw new RangeError('PDF image source budget exceeded.')
        assets.set(asset.id, Object.freeze({ id: asset.id, format: asset.format, blob: asset.blob }))
      }
    }
    const inspected = source ? await this.inspect(id, source, options) : null
    const original = inspected?.pages ?? []
    const permissions = inspected?.information.permissions
    if (permissions && (!permissions.assemble && (
      pages.length !== original.length || pages.some((page, index) => page.sourceIndex !== index || page.rotation !== original[index]?.rotation)
    ) || pages.some(page =>
      !permissions.modify && (page.links?.length || page.removedLinks?.length || page.textEdits?.length || page.contentObjects !== undefined)
      || !permissions.annotate && (page.annotations?.length || page.removedAnnotations?.length || page.annotationOrder?.length)
      || !permissions.fill && page.formValues?.length
    ))) throw new Error('PDF file permissions deny changes in this snapshot.')
    const retained = new Set<number>()
    const nativeOwners = new Map(inspected?.links.map(link => [link.id, link] as const))
    const sourceAnnotations = new Map<number, NativePdfAnnotation[]>()
    for (const annotation of inspected?.annotations ?? []) {
      const list = sourceAnnotations.get(annotation.sourceIndex) ?? []
      list.push(annotation)
      sourceAnnotations.set(annotation.sourceIndex, list)
    }
    const nativeFields = inspected?.fields ?? []
    const fieldsById = nativeFormFieldsById(nativeFields, new Set(pages.map(page => page.sourceIndex)))
    const hiddenResets = hiddenPdfResetFields(inspected?.formSubmission, pages)
    const nativeObjects = indexSourcePages(inspected?.contentObjects)
    for (const page of pages) {
      if (page.removedLinks?.some(id => nativeOwners.get(id)?.sourceIndex !== page.sourceIndex)) throw new TypeError('Removed link does not belong to its PDF source page.')
      for (const link of page.links ?? []) {
        const source = nativeOwners.get(link.id)
        if (!source && !link.preserveSourceTarget) continue
        if (!source || source.sourceIndex !== page.sourceIndex || !page.removedLinks?.includes(link.id)) {
          throw new TypeError('Replaced link does not belong to its PDF source page.')
        }
        translatedPdfLinkGeometry(source.bounds, link.bounds, undefined, page.rotation)
      }
      const native = page.sourceIndex === null ? [] : sourceAnnotations.get(page.sourceIndex) ?? []
      for (const edit of page.formValues ?? []) {
        const widgets = fieldsById.get(edit.fieldId)
        const hidden = hiddenResets.get(edit.fieldId)
        if (!widgets && hidden && edit.reset && page.sourceIndex !== null && hidden.sourceIndices.includes(page.sourceIndex)
          && samePdfFormValue(hidden.hiddenResetValue, edit.value)) continue
        if (!widgets?.some(widget => widget.sourceIndex === page.sourceIndex)) throw new TypeError('PDF form field does not belong to the page.')
        validatePdfFieldValue(widgets, edit.value, edit.reset)
      }
      for (const object of page.contentObjects ?? []) {
        if (!object.image || assets.has(object.image.assetId)) continue
        const sourceImages = page.sourceIndex === null ? [] : nativeObjects.get(page.sourceIndex) ?? []
        if (!sourceImages.some(candidate => candidate.image?.assetId === object.image?.assetId)) {
          throw new TypeError('PDF snapshot image source is missing.')
        }
      }
      const byId = new Map(native.map(annotation => [annotation.id, annotation]))
      if (page.removedAnnotations?.some(id => !byId.has(id))) throw new TypeError('Removed annotation does not belong to its PDF source page.')
      if (page.annotations?.some(annotation => {
        const original = byId.get(annotation.id)
        if (annotation.stampImageAssetId && (original || !assets.has(annotation.stampImageAssetId))) return true
        if (annotation.stampName === PDF_CUSTOM_IMAGE_STAMP && !annotation.stampImageAssetId && original?.stampName !== annotation.stampName) return true
        return original && (original.kind !== annotation.kind || !page.removedAnnotations?.includes(annotation.id))
      })) throw new TypeError('Invalid replaced PDF annotation.')
      const visible = visibleAnnotations(page, native)
      const sourceObjects = page.sourceIndex === null ? [] : nativeObjects.get(page.sourceIndex) ?? []
      const sourceStack = page.sourceIndex === null ? undefined : original[page.sourceIndex]?.elementStack
      if (permissions && (!permissions.modify || !permissions.annotate) && sourceStack !== page.elementStack) {
        const owner = pdfStackProjectionOwner({ elementStack: sourceStack, content: sourceObjects, annotation: native },
          { elementStack: page.elementStack, content: storedContentObjects(page, sourceObjects), annotation: visible })
        if (!permissions.modify && owner !== 'annotation' || !permissions.annotate && owner !== 'content') {
          throw new Error('PDF file permissions deny changes in this snapshot.')
        }
      }
      if (page.elementStack && !validPdfElementStack(page.elementStack, storedContentObjects(page, sourceObjects).length, visible.length)) {
        throw new TypeError('Invalid PDF element layer order.')
      }
      const visibleIds = new Set(visible.map(annotation => annotation.id))
      if (page.annotationOrder && (page.annotationOrder.length !== visibleIds.size || page.annotationOrder.some(id => !visibleIds.has(id)))) {
        throw new TypeError('Invalid PDF annotation layer order.')
      }
      for (const annotation of page.annotations ?? []) {
        if (annotation.parentId && (!visibleIds.has(annotation.parentId)
          || annotationThread(visible, annotation.id).has(annotation.parentId))) throw new TypeError('Invalid PDF annotation parent.')
      }
      if (page.sourceIndex === null) {
        this.validateBlank(page)
        if (page.blankFrameSourceIndex !== undefined) {
          const basis = original[page.blankFrameSourceIndex]
          if (!basis || basis.width !== page.width || basis.height !== page.height) throw new TypeError('Invalid inherited PDF page frame.')
        }
        continue
      }
      const match = original[page.sourceIndex]
      if (!match || match.width !== page.width || match.height !== page.height || retained.has(page.sourceIndex)) {
        throw new TypeError('The PDF snapshot page does not match its source.')
      }
      retained.add(page.sourceIndex)
    }
    const edits = pages.flatMap(page => {
      if (page.sourceIndex === null || !page.textEdits?.length) return []
      const before = pdfTextEditsBeforeObjects(page)
      return [{ sourceIndex: page.sourceIndex, edits: page.textEdits,
        ...(before ? { textEditsBeforeObjects: before } : {}),
        ...(before && (page.sourceContentObjectIds === undefined || page.contentObjects === undefined) ? { includeSourceContentObjects: true } : {}),
        ...(page.sourceContentObjectIds === undefined ? {} : { sourceContentObjectIds: page.sourceContentObjectIds }) }]
    })
    if (source && edits.length) {
      const userId = this.commands.currentUserId
      const controller = new AbortController()
      const signal = options.signal ? AbortSignal.any([options.signal, controller.signal]) : controller.signal
      this.availableId(id)
      this.opening.set(id, controller)
      try {
        const password = inspected?.information.permissions ? pdfPassword(options.password ?? '') : undefined
        try {
          const replacements = await runNativePdf(this.nativeWorker(id), id, 0,
            { type: 'replace', source, pages: edits, sourcePassword: password }, { ...options, signal })
          replacements.forEach(({ sourceContentObjects }, index) => {
            if (sourceContentObjects !== undefined) this.sourceObjectsAfterTextEdits.set(edits[index]!.edits, Object.freeze(sourceContentObjects))
          })
        } finally { password?.fill(0) }
        signal.throwIfAborted()
        this.commands.assertContentReadAllowed(id)
        if (userId !== this.commands.currentUserId || this.opening.get(id) !== controller) throw cancelPdfTask()
      } finally {
        if (this.opening.get(id) === controller) this.opening.delete(id)
      }
    }
    if (overrides.size) pages = [...applyPdfFormOverrides(pages, nativeFields, overrides, hiddenResets)]
    return this.adopt(id, name, source, pages, options.makeCurrent, original[0] ?? snapshot.paperSize, inspected ?? undefined, assets, options.password)
  }

  setActive(id: string): void {
    this.assert(this.requireUnit(id), 'view')
    this.active.value = id
  }

  hasId(id: string): boolean { return this.units.has(id) || this.opening.has(id) }

  captureSynchronizedUnit(id: string) {
    const unit = this.requireUnit(id)
    const current = () => this.units.get(id) === unit && !this.commands.isDisposed
    this.assert(unit, 'view')
    return {
      current,
      read: () => { this.assert(unit, 'view'); return snapshotOfPdfUnit(unit) },
      apply: (snapshot: PdfSnapshot, revision: number, options?: PdfOpenOptions, sameSource = false) =>
        this.applyConfirmedSnapshot(unit, snapshot, revision, options, sameSource),
      guardWrite: (guard: (before: PdfSnapshot, after: PdfSnapshot) => void): Disposable => {
        unit.writeGuards.add(guard)
        return { dispose: () => { unit.writeGuards.delete(guard) } }
      },
      guardFormField: (guard: (fieldId: string, pageIds: readonly string[]) => boolean): Disposable => {
        unit.formGuards.add(guard)
        return { dispose: () => { unit.formGuards.delete(guard) } }
      },
      onClose: (callback: () => void): Disposable => {
        unit.closeListeners.add(callback)
        return { dispose: () => { unit.closeListeners.delete(callback) } }
      },
    }
  }

  private async applyConfirmedSnapshot(unit: PdfUnit, snapshot: PdfSnapshot, revision: number, options: PdfOpenOptions = {}, sameSource = false): Promise<boolean> {
    const user = this.commands.currentUserId
    const current = () => {
      options.signal?.throwIfAborted()
      this.assert(unit, 'view')
      if (unit.revision !== revision || this.commands.currentUserId !== user) throw cancelPdfTask()
    }
    current()
    if (snapshot.id !== unit.id) throw new TypeError('Confirmed PDF snapshot belongs to another unit.')
    const credentials = this.credentials.get(unit)
    const password = options.password ?? (credentials && new TextDecoder().decode(credentials))
    const incoming = sameSource ? { ...snapshot, source: unit.source } : snapshot
    const prepared = await this.restore(incoming, { ...options, password, id: this.availableId(), makeCurrent: false })
    try {
      current()
      const candidate = this.requireUnit(prepared.getId())
      const [before, after] = this.rebaseConfirmedHistory(unit, candidate)
      const nextCredential = this.credentials.get(candidate)?.slice()
      credentials?.fill(0)
      this.credentials.delete(unit)
      if (nextCredential) this.credentials.set(unit, nextCredential)
      unit.name = candidate.name
      unit.paperSize = candidate.paperSize
      unit.before = before
      unit.after = after
      this.publish(unit, capturePdfContent(candidate))
      return true
    } finally { this.close(prepared.getId()) }
  }

  private rebaseConfirmedHistory(unit: PdfUnit, confirmed: PdfUnit): [PdfHistoryEntry[], PdfHistoryEntry[]] {
    const current = snapshotOfPdfUnit(unit)
    const incoming = { ...snapshotOfPdfUnit(confirmed), id: unit.id }
    const replacement = capturePdfContent(confirmed)
    const rebase = (list: readonly PdfHistoryEntry[]): PdfHistoryEntry[] => {
      const next = rebasePdfHistorySnapshots(current, incoming, list.map(entry => snapshotOfPdfUnit(unit, entry.state)))
      try {
        return next.map((rebased, index) => {
          const entry = list[list.length - next.length + index]!
          // Rebased page DTOs are cloned. Retain the already verified source
          // inventory when the source identity and the old edit prefix agree.
          const priorPages = new Map(entry.state.pages.map(page => [page.id, page]))
          const pages = adoptPages(rebased.pages.map(page => {
            const prior = priorPages.get(page.id), edits = prior?.textEdits
            if (page.sourceContentObjectIds !== undefined && page.contentObjects !== undefined
              || !edits || !page.textEdits || page.sourceIndex !== prior?.sourceIndex
              || !this.sourceObjectsAfterTextEdits.has(edits) || JSON.stringify(page.textEdits) !== JSON.stringify(edits)) return page
            return { ...page, textEdits: edits }
          }))
          validateAnnotationEdits(pages)
          validatePdfTextEdits(pages)
          validateContentObjectEdits(pages)
          return { action: entry.action, state: { ...replacement, pages,
            imageAssets: new Map(rebased.imageAssets?.map(asset => [asset.id, asset])) } }
        })
      } catch { return [] }
    }
    return [rebase(unit.before), rebase(unit.after)]
  }
  getActiveId(): string | undefined { return this.active.value }
  deactivate(): void { this.active.value = undefined }

  private prepareOutput(unit: PdfUnit, action: 'save' | 'export' | 'print' | 'assemble', signal?: AbortSignal): void {
    signal?.throwIfAborted()
    this.assert(unit, action)
    const user = this.commands.currentUserId
    if (!this.workbench.prepareOutput(unit.id) || this.commands.currentUserId !== user) throw cancelPdfTask()
    this.assert(unit, action)
  }

  splitThroughCommand(unit: PdfUnit, groups: readonly (readonly string[])[], options: PdfSplitOptions): AsyncGenerator<File, void, void> {
    const settings = snapshotPdfOutputOptions(options)
    this.assert(unit, 'export')
    const plan = pdfExportGroups(unit.pages, groups)
    this.prepareOutput(unit, 'export', settings.signal)
    const view = this.captureView(unit.id)
    const title = settings.fileName ?? unit.name
    const nextFile = async (pageIds: readonly string[], index: number) => {
      settings.signal?.throwIfAborted()
      view.assertCurrent()
      const fileName = pdfExportPartName(title, index, plan.length)
      // An iterator can be resumed after the user has begun another draft.
      // Only the initial preparation may commit input on behalf of this split.
      const file = await this.exportPrepared(unit, snapshotPdfOutputOptions({ ...settings, fileName, pageIds }))
      settings.signal?.throwIfAborted()
      view.assertCurrent()
      return file
    }
    return (async function* () {
      for (const [index, ids] of plan.entries()) yield await nextFile(ids, index)
    })()
  }

  async exportThroughCommand(unit: PdfUnit, options: PdfExportOptions): Promise<File> {
    options = snapshotPdfOutputOptions(options)
    this.prepareOutput(unit, pdfOutputCapability(options), options.signal)
    return this.exportPrepared(unit, options)
  }

  private async exportPrepared(unit: PdfUnit, options: PdfExportOptions): Promise<File> {
    const action = pdfOutputCapability(options)
    const params = { unitId: unit.id, options }
    const revision = unit.revision, userId = this.commands.currentUserId
    this.asyncTargets.set(params, { unit, revision, userId })
    try {
      const result = await this.commands.executeCommand<typeof params, File | false>(PDF_COMMANDS.export, params)
      if (result === false) throw new DOMException('PDF export cancelled.', 'AbortError')
      this.assert(unit, action)
      if (unit.revision !== revision || this.commands.currentUserId !== userId) throw cancelPdfTask()
      return result
    } finally { this.asyncTargets.delete(params) }
  }

  async sanitizeThroughCommand(unit: PdfUnit, options: PdfSanitizeOptions): Promise<File> {
    options = snapshotPdfOutputOptions(options)
    this.prepareOutput(unit, 'export', options.signal)
    const revision = unit.revision, userId = this.commands.currentUserId
    const params = { unitId: unit.id, options }
    this.asyncTargets.set(params, { unit, revision, userId })
    try {
      const result = await this.commands.executeCommand<typeof params, File | false>(PDF_COMMANDS.sanitize, params)
      this.assert(unit, 'export')
      if (result === false || unit.revision !== revision || this.commands.currentUserId !== userId) throw cancelPdfTask()
      return result
    } finally { this.asyncTargets.delete(params) }
  }

  async protectionThroughCommand(unit: PdfUnit, options: PdfProtectionOutputOptions & PdfFilePermissionSettings,
    input?: { openingPassword: string; ownerPassword: string }): Promise<File> {
    options = snapshotPdfOutputOptions(options)
    this.prepareOutput(unit, 'export', options.signal)
    const revision = unit.revision, userId = this.commands.currentUserId
    const params = { unitId: unit.id, options }
    this.asyncTargets.set(params, { unit, revision, userId })
    let opening: Uint8Array<ArrayBuffer> | undefined, owner: Uint8Array<ArrayBuffer> | undefined
    try {
      if (input) {
        opening = pdfPassword(input.openingPassword)
        owner = pdfPassword(input.ownerPassword)
        if (!owner.length) throw new TypeError('A PDF owner password is required.')
        this.newCredentials.set(params, { opening, owner })
      }
      const result = await this.commands.executeCommand<typeof params, File | false>(input ? PDF_COMMANDS.protect : PDF_COMMANDS.removeProtection, params)
      this.assert(unit, 'export')
      if (result === false || unit.revision !== revision || this.commands.currentUserId !== userId) throw cancelPdfTask()
      return result
    } finally {
      this.asyncTargets.delete(params)
      this.newCredentials.delete(params)
      opening?.fill(0)
      owner?.fill(0)
    }
  }

  async downloadAsThroughCommand(unit: PdfUnit, format: PdfDownloadFormat, options: PdfDownloadOptions): Promise<File> {
    options = snapshotPdfOutputOptions(options)
    this.assert(unit, 'export')
    if (pdfDownloadRequiresCopy(format)) this.assert(unit, 'copy')
    this.prepareOutput(unit, 'export', options.signal)
    const revision = unit.revision, userId = this.commands.currentUserId
    const params = { unitId: unit.id, format, options }
    this.asyncTargets.set(params, { unit, revision, userId })
    try {
      const result = await this.commands.executeCommand<typeof params, File | false>(PDF_COMMANDS.downloadAs, params)
      this.assert(unit, 'export')
      if (pdfDownloadRequiresCopy(format)) this.assert(unit, 'copy')
      if (result === false || unit.revision !== revision || this.commands.currentUserId !== userId) throw cancelPdfTask()
      return result
    } finally { this.asyncTargets.delete(params) }
  }

  isPrinting(): boolean { return this.printing.value }

  async printThroughCommand(unit: PdfUnit, options: PdfPrintOptions): Promise<boolean> {
    options = snapshotPdfOutputOptions(options)
    if (this.isPrinting()) return false
    this.assertCommandAvailable(PDF_COMMANDS.print, unit.id)
    this.prepareOutput(unit, 'print', options.signal)
    const params = { unitId: unit.id, options }
    this.asyncTargets.set(params, { unit, revision: unit.revision, userId: this.commands.currentUserId })
    try { return await this.commands.executeCommand<typeof params, boolean>(PDF_COMMANDS.print, params) }
    finally { this.asyncTargets.delete(params) }
  }

  async searchThroughCommand(unit: PdfUnit, query: string, options: PdfSearchOptions): Promise<PdfSearchOutcome> {
    this.assert(unit, 'view')
    const revision = unit.revision, userId = this.commands.currentUserId
    const params = { unitId: unit.id, query, options }
    this.asyncTargets.set(params, { unit, revision, userId })
    try {
      const result = await this.commands.executeCommand<typeof params, PdfSearchOutcome | false>(PDF_COMMANDS.search, params)
      if (result === false) throw new DOMException('PDF search cancelled.', 'AbortError')
      this.assert(unit, 'view')
      if (unit.revision !== revision || userId !== this.commands.currentUserId) throw cancelPdfTask()
      return result
    } finally { this.asyncTargets.delete(params) }
  }

  async replaceThroughCommand(unit: PdfUnit, query: string, replacement: string, options: PdfReplaceOptions): Promise<number> {
    this.assert(unit, 'edit')
    const params = { unitId: unit.id, query, replacement, options }
    const userId = this.commands.currentUserId
    this.asyncTargets.set(params, { unit, revision: unit.revision, userId })
    try {
      const result = await this.commands.executeCommand<typeof params, number | false>(PDF_COMMANDS.replaceText, params)
      if (result === false) throw new DOMException('PDF replacement cancelled.', 'AbortError')
      if (userId !== this.commands.currentUserId) throw cancelPdfTask()
      return result
    } finally { this.asyncTargets.delete(params) }
  }

  async appendThroughCommand(unit: PdfUnit, files: File | readonly File[], options: PdfAppendOptions): Promise<PdfAppendOutcome> {
    this.assert(unit, 'assemble')
    const params = { unitId: unit.id, files, options }
    const userId = this.commands.currentUserId
    this.asyncTargets.set(params, { unit, revision: unit.revision, userId })
    try {
      const result = await this.commands.executeCommand<typeof params, PdfAppendOutcome | false>(PDF_COMMANDS.appendPages, params)
      if (result === false || userId !== this.commands.currentUserId) throw cancelPdfTask()
      return result
    } finally { this.asyncTargets.delete(params) }
  }

  async copyPageThroughCommand(unit: PdfUnit, pageId: string, options: NativePdfTaskOptions): Promise<PdfCopyPageOutcome | null> {
    this.assert(unit, 'assemble')
    this.assert(unit, 'copy')
    const params = { unitId: unit.id, pageId, options }
    const request = pdfPageCopyCommandParts(params)
    request.assertCurrent()
    this.asyncTargets.set(params, { unit, revision: unit.revision, userId: this.commands.currentUserId, assertCurrent: request.assertCurrent })
    try {
      const result = await this.commands.executeCommand<typeof params, PdfCopyPageOutcome | false>(PDF_COMMANDS.copyPage, params)
      return result === false ? null : result
    } finally { this.asyncTargets.delete(params) }
  }

  async changePageFrameThroughCommand(unit: PdfUnit, change: PdfPageFrameChange, options: NativePdfTaskOptions): Promise<boolean> {
    this.assert(unit, 'edit')
    const params = { unitId: unit.id, change, options }
    const userId = this.commands.currentUserId
    this.asyncTargets.set(params, { unit, revision: unit.revision, userId })
    try {
      const result = await this.commands.executeCommand<typeof params, boolean>(PDF_COMMANDS.changePageFrame, params)
      if (userId !== this.commands.currentUserId) throw cancelPdfTask()
      return result
    } finally { this.asyncTargets.delete(params) }
  }
  async updateMetadataThroughCommand(unit: PdfUnit, patch: PdfMetadataPatch, options: NativePdfTaskOptions): Promise<boolean> {
    this.assert(unit, 'edit')
    const params = { unitId: unit.id, patch, options }
    const userId = this.commands.currentUserId
    this.asyncTargets.set(params, { unit, revision: unit.revision, userId })
    try {
      const result = await this.commands.executeCommand<typeof params, boolean>(PDF_COMMANDS.updateMetadata, params)
      if (userId !== this.commands.currentUserId) throw cancelPdfTask()
      return result
    } finally { this.asyncTargets.delete(params) }
  }

  async editOutlineThroughCommand(unit: PdfUnit, changes: readonly PdfOutlineChange[], options: NativePdfTaskOptions): Promise<boolean> {
    this.assert(unit, 'assemble')
    const params = { unitId: unit.id, changes, options }
    const userId = this.commands.currentUserId
    this.asyncTargets.set(params, { unit, revision: unit.revision, userId })
    try {
      const result = await this.commands.executeCommand<typeof params, boolean>(PDF_COMMANDS.editOutline, params)
      if (userId !== this.commands.currentUserId) throw cancelPdfTask()
      return result
    } finally { this.asyncTargets.delete(params) }
  }

  async applyRedactionsThroughCommand(unit: PdfUnit, selections: readonly PdfRedactionSelection[], options: NativePdfTaskOptions): Promise<boolean> {
    this.assert(unit, 'edit')
    const params = { unitId: unit.id, selections, options }
    const userId = this.commands.currentUserId
    this.asyncTargets.set(params, { unit, revision: unit.revision, userId })
    try {
      const result = await this.commands.executeCommand<typeof params, boolean>(PDF_COMMANDS.applyRedactions, params)
      if (userId !== this.commands.currentUserId) throw cancelPdfTask()
      return result
    } finally { this.asyncTargets.delete(params) }
  }

  async ocrThroughCommand(unit: PdfUnit, options: PdfOcrOptions, selections?: readonly PdfOcrSelection[]): Promise<boolean> {
    this.assert(unit, 'edit')
    const params = selections === undefined ? Object.freeze({ unitId: unit.id, options }) : { unitId: unit.id, options, selections }
    const userId = this.commands.currentUserId
    this.asyncTargets.set(params, { unit, revision: unit.revision, userId })
    try {
      const id = selections === undefined ? PDF_COMMANDS.recognizeText : PDF_COMMANDS.applyOcr
      const result = await this.commands.executeCommand<typeof params, boolean>(id, params)
      if (userId !== this.commands.currentUserId) throw cancelPdfTask()
      return result
    } finally { this.asyncTargets.delete(params) }
  }

  async exportEditableOcrThroughCommand(unit: PdfUnit, options: PdfEditableOcrOptions): Promise<File | null> {
    options = snapshotPdfOutputOptions(options)
    this.assert(unit, 'export')
    this.assert(unit, 'copy')
    const params = { unitId: unit.id, options }
    this.asyncTargets.set(params, { unit, revision: unit.revision, userId: this.commands.currentUserId })
    try {
      const result = await this.commands.executeCommand<typeof params, File | false>(PDF_COMMANDS.exportEditableOcr, params)
      return result || null
    } finally { this.asyncTargets.delete(params) }
  }

  async submitFormThroughCommand(unit: PdfUnit, actionId: string, options?: PdfSubmitFormOptions): Promise<PdfFormSubmissionResult | null> {
    this.assert(unit, 'fill')
    const userId = this.commands.currentUserId
    options?.signal?.throwIfAborted()
    if (!this.workbench.prepareOutput(unit.id) || this.commands.currentUserId !== userId) throw cancelPdfTask()
    this.assert(unit, 'fill')
    const params = { unitId: unit.id, actionId, options: options?.widgetPoint
      ? { ...options, widgetPoint: Object.freeze([...options.widgetPoint]) as readonly [number, number] } : options }
    this.asyncTargets.set(params, { unit, revision: unit.revision, userId: this.commands.currentUserId })
    try {
      const result = await this.commands.executeCommand<typeof params, PdfFormSubmissionResult | false>(PDF_COMMANDS.submitForm, params)
      return result || null
    } finally { this.asyncTargets.delete(params) }
  }

  private async submitForm(unit: PdfUnit, actionId: string, options?: PdfSubmitFormOptions): Promise<PdfFormSubmissionResult> {
    const active = this.formSubmissions.get(unit) ?? new Set<string>()
    if (active.has(actionId)) throw new Error('此 PDF 表单已在提交。')
    this.formSubmissions.set(unit, active)
    active.add(actionId)
    try { return await this.submitFormRequest(unit, actionId, options) }
    finally {
      active.delete(actionId)
      if (!active.size) this.formSubmissions.delete(unit)
    }
  }

  private async submitFormRequest(unit: PdfUnit, actionId: string, options?: PdfSubmitFormOptions): Promise<PdfFormSubmissionResult> {
    this.assert(unit, 'fill')
    options?.signal?.throwIfAborted()
    const revision = unit.revision, user = this.commands.currentUserId
    const services = officePluginsFor(this.commands), key = OFFICE_PLATFORM_SERVICES.pdfFormSubmission
    const owner = services.serviceOwner(key)
    const service = services.findService(key) ?? defaultFormSubmission
    const fieldAllowed = this.formFieldPermission(unit)
    const widgetPoint = options?.widgetPoint && [...options.widgetPoint] as const
    const result = preparePdfFormSubmission(unit.formSubmission, unit.pages, actionId, { formats: service.formats, supportsPdfGetBody: service.supportsPdfGetBody, allowField: fieldAllowed, widgetPoint })
    if (!result.ok) {
      const fields = result.issue.fields.map(field => field.label || field.name).join('、')
      throw new Error(fields ? `${result.issue.message} ${fields}` : result.issue.message)
    }
    const request = result.request
    const controller = new AbortController()
    const signal = options?.signal ? AbortSignal.any([options.signal, controller.signal]) : controller.signal
    const release = services.onServiceChanged(key, () => controller.abort(cancelPdfTask()))
    unit.tasks.add(controller)
    const check = () => {
      signal.throwIfAborted()
      this.assert(unit, 'fill')
      if (request.format === 'pdf') this.assert(unit, 'export')
      if (unit.revision !== revision || this.commands.currentUserId !== user || services.serviceOwner(key) !== owner) throw cancelPdfTask()
    }
    try {
      check()
      const pdf = request.format === 'pdf' ? await this.exportThroughCommand(unit, { ...options, signal }) : undefined
      check()
      // Re-evaluate field guards after the asynchronous native write.
      const ready = preparePdfFormSubmission(unit.formSubmission, unit.pages, actionId,
        { formats: service.formats, supportsPdfGetBody: service.supportsPdfGetBody, allowField: this.formFieldPermission(unit), widgetPoint })
      if (!ready.ok) throw new Error(ready.issue.message)
      check()
      const chained = unit.formSubmission?.actions.find(entry => entry.id === actionId)?.resetSteps?.length
      const targets = chained ? this.resetActionTargets(unit, actionId, true) : []
      if (targets.length) this.assertCommandAvailable(PDF_COMMANDS.resetFormFields, unit.id)
      check()
      const response = await service.submit(pdf ? Object.freeze({ ...ready.request, pdf }) : ready.request, { signal, unitId: unit.id })
      check()
      if (targets.length && (response.status === undefined || response.status >= 200 && response.status < 300)) {
        this.assertCommandAvailable(PDF_COMMANDS.resetFormFields, unit.id)
        const current = this.resetActionTargets(unit, actionId, true)
        check()
        if (current.length !== targets.length || current.some((id, index) => targets[index] !== id)) {
          throw new Error('表单已提交，字段权限已变化，未重置。')
        }
        this.resetFormValues(unit, current, 'default', true)
      }
      return response
    } finally {
      unit.tasks.delete(controller)
      release.dispose()
    }
  }

  async designFormFieldsThroughCommand(unit: PdfUnit, change: PdfFormDesignChange, options: NativePdfTaskOptions): Promise<boolean> {
    this.assert(unit, 'edit')
    const params = { unitId: unit.id, change, options }
    const userId = this.commands.currentUserId
    this.asyncTargets.set(params, { unit, revision: unit.revision, userId })
    try {
      const result = await this.commands.executeCommand<typeof params, boolean>(PDF_COMMANDS.designFormFields, params)
      if (userId !== this.commands.currentUserId) throw cancelPdfTask()
      return result
    } finally { this.asyncTargets.delete(params) }
  }

  cropImageThroughCommand(unit: PdfUnit, params: PdfImageCropCommandParams, current?: () => boolean): boolean {
    const assertCurrent = () => { if (current && !current()) throw cancelPdfTask() }
    this.asyncTargets.set(params, { unit, revision: unit.revision, userId: this.commands.currentUserId, assertCurrent })
    try { return this.commands.executeCommandSync(PDF_COMMANDS.cropImage, params) }
    finally { this.asyncTargets.delete(params) }
  }

  async copyObjectsThroughCommand(unit: PdfUnit, pageId: string, ids: readonly string[],
    options?: NativePdfTaskOptions): Promise<readonly PdfObjectClipboardData[] | null> {
    this.assert(unit, 'copy')
    const params = { unitId: unit.id, pageId, ids: [...ids], options }
    const revision = unit.revision, userId = this.commands.currentUserId
    this.asyncTargets.set(params, { unit, revision, userId })
    try {
      const result = await this.commands.executeCommand<typeof params, readonly PdfObjectClipboardData[] | false>(PDF_COMMANDS.copyContentObjects, params)
      this.assert(unit, 'copy')
      if (revision !== unit.revision || userId !== this.commands.currentUserId) throw cancelPdfTask()
      return result || null
    } finally { this.asyncTargets.delete(params) }
  }

  async pasteObjectsThroughCommand(unit: PdfUnit, pageId: string, data: readonly PdfObjectClipboardData[],
    options?: NativePdfTaskOptions): Promise<readonly string[] | null> {
    this.assert(unit, 'edit')
    const params = { unitId: unit.id, pageId, data: normalizePdfClipboardBatch(data), options }
    const userId = this.commands.currentUserId
    this.asyncTargets.set(params, { unit, revision: unit.revision, userId })
    try {
      const result = await this.commands.executeCommand<typeof params, readonly string[] | false>(PDF_COMMANDS.pasteContentObjects, params)
      if (userId !== this.commands.currentUserId) throw cancelPdfTask()
      return result || null
    } finally { this.asyncTargets.delete(params) }
  }

  async copyObjectThroughCommand(unit: PdfUnit, pageId: string, id: string,
    options?: NativePdfTaskOptions): Promise<PdfObjectClipboardData | null> {
    this.assert(unit, 'copy')
    const params = { unitId: unit.id, pageId, id, options }
    const revision = unit.revision, userId = this.commands.currentUserId
    this.asyncTargets.set(params, { unit, revision, userId })
    try {
      const result = await this.commands.executeCommand<typeof params, PdfObjectClipboardData | false>(PDF_COMMANDS.copyContentObject, params)
      this.assert(unit, 'copy')
      if (revision !== unit.revision || userId !== this.commands.currentUserId) throw cancelPdfTask()
      return result || null
    } finally { this.asyncTargets.delete(params) }
  }

  async pasteObjectThroughCommand(unit: PdfUnit, pageId: string, data: PdfObjectClipboardData,
    options?: NativePdfTaskOptions): Promise<string | null> {
    this.assert(unit, 'edit')
    const params = { unitId: unit.id, pageId, data: normalizePdfObjectClipboard(data), options }
    const userId = this.commands.currentUserId
    this.asyncTargets.set(params, { unit, revision: unit.revision, userId })
    try {
      const result = await this.commands.executeCommand<typeof params, string | false>(PDF_COMMANDS.pasteContentObject, params)
      if (userId !== this.commands.currentUserId) throw cancelPdfTask()
      return result || null
    } finally { this.asyncTargets.delete(params) }
  }

  async imageThroughCommand(unit: PdfUnit, request: PdfImageCommand): Promise<string | boolean> {
    this.assert(unit, !('id' in request) && request.imageStamp ? 'annotate' : 'edit')
    const params = { unitId: unit.id, ...request }
    const userId = this.commands.currentUserId
    this.asyncTargets.set(params, { unit, revision: unit.revision, userId })
    try {
      const command = 'id' in request ? PDF_COMMANDS.replaceImage : request.imageStamp ? PDF_COMMANDS.addImageStamp : request.visualSignature ? PDF_COMMANDS.addVisualSignature : PDF_COMMANDS.addImage
      const result = await this.commands.executeCommand<typeof params, string | boolean>(command, params)
      if (userId !== this.commands.currentUserId) throw cancelPdfTask()
      return result
    } finally { this.asyncTargets.delete(params) }
  }

  private assertSigner(unit: PdfUnit, owner: symbol | undefined): void {
    this.assert(unit, 'edit')
    this.assert(unit, 'copy')
    this.assert(unit, 'export')
    this.assertCommandAvailable(PDF_COMMANDS.signCopy, unit.id)
    if (unit.information?.signed || unit.information?.permissions || this.credentials.has(unit)) {
      throw new Error('证书签署只支持未签名且未加密的 PDF 副本。')
    }
    if (!owner || officePluginsFor(this.commands).serviceOwner(OFFICE_PLATFORM_SERVICES.pdfSigner) !== owner) {
      throw new Error('PDF 签署服务不可用或已经更换。')
    }
  }

  async signCopyThroughCommand(unit: PdfUnit, options: PdfSignOptions): Promise<File> {
    const owner = officePluginsFor(this.commands).serviceOwner(OFFICE_PLATFORM_SERVICES.pdfSigner)
    const params = { unitId: unit.id, options: snapshotPdfOutputOptions(options) }
    this.assertSigner(unit, owner)
    this.prepareOutput(unit, 'export', params.options.signal)
    this.assertSigner(unit, owner)
    const revision = unit.revision, userId = this.commands.currentUserId
    this.asyncTargets.set(params, { unit, revision, userId })
    try {
      const file = await this.commands.executeCommand<typeof params, File | false>(PDF_COMMANDS.signCopy, params)
      this.assertSigner(unit, owner)
      params.options.signal?.throwIfAborted()
      if (file === false || revision !== unit.revision || this.commands.currentUserId !== userId) throw cancelPdfTask()
      return file
    } finally { this.asyncTargets.delete(params) }
  }

  private async signCopy(unit: PdfUnit, options: PdfSignOptions): Promise<File> {
    const registry = officePluginsFor(this.commands), key = OFFICE_PLATFORM_SERVICES.pdfSigner
    const owner = registry.serviceOwner(key), signer = registry.findService(key)
    if (!signer) throw new Error('PDF 签署服务不可用。')
    const revision = unit.revision, user = this.commands.currentUserId
    const name = nameValue(options.fileName ?? `${unit.name.replace(/\.pdf$/i, '')}-signed.pdf`).replace(/[\\/:*?"<>|]/g, '_')
    const fileName = /\.pdf$/i.test(name) ? name : `${name}.pdf`
    const controller = new AbortController()
    const signal = options.signal ? AbortSignal.any([options.signal, controller.signal]) : controller.signal
    const release = registry.onServiceChanged(key, () => {
      if (registry.serviceOwner(key) !== owner) controller.abort(cancelPdfTask())
    })
    const check = () => {
      this.assertSigner(unit, owner)
      signal.throwIfAborted()
      if (unit.revision !== revision || this.commands.currentUserId !== user) throw cancelPdfTask()
    }
    unit.tasks.add(controller)
    try {
      check()
      const base = capturePdfContent(unit)
      const reservation = await runNativePdf(this.nativeWorker(unit.id), unit.id, revision, {
        type: 'prepareSignature', source: base.source, plan: pagePlan(base.pages, base.links, base.annotations),
        images: contentImageAssets(base.pages, base.imageAssets),
      }, { ...options, signal })
      check()
      const signed = await signPdfReservation(reservation, signer, { unitId: unit.id, revision, fileName, signal }, check)
      check()
      const authorityPins = this.commands.pdfTrustedAuthorityFingerprints, pins = this.commands.pdfTrustedSignerFingerprints
      const reports = await runNativePdf(this.nativeWorker(unit.id), unit.id, revision, {
        type: 'signatures', source: signed.file, authorityPins, supplemental: this.commands.pdfAuthorityCertificates,
      }, { ...options, signal })
      check()
      const verified = await checkPdfRevocation(
        applyPdfSignerPins(reports, pins, undefined, authorityPins, this.commands.pdfBlockedCertificateFingerprints),
        this.commands.pdfRevocationProvider, signal, check)
      check()
      const timed = await checkPdfTimestamps(verified, this.commands.pdfTimestampProvider, signal, check)
      check()
      assertSignedPdf(timed, signed, !!(pins.length || authorityPins.length))
      return signed.file
    } finally {
      release.dispose()
      unit.tasks.delete(controller)
    }
  }

  async inspectSignaturesThroughCommand(unit: PdfUnit, options: NativePdfTaskOptions): Promise<readonly PdfNativeSignatureReport[]> {
    this.assert(unit, 'view')
    const params = { unitId: unit.id, options }
    const revision = unit.revision, userId = this.commands.currentUserId
    this.asyncTargets.set(params, { unit, revision, userId })
    try {
      const result = await this.commands.executeCommand<typeof params, readonly PdfNativeSignatureReport[] | false>(PDF_COMMANDS.inspectSignatures, params)
      this.assert(unit, 'view')
      if (unit.revision !== revision || this.commands.currentUserId !== userId || result === false) throw cancelPdfTask()
      return result
    } finally { this.asyncTargets.delete(params) }
  }

  private async inspectSignatures(unit: PdfUnit, options: NativePdfTaskOptions): Promise<readonly PdfNativeSignatureReport[]> {
    this.assert(unit, 'view')
    this.assertCommandAvailable(PDF_COMMANDS.inspectSignatures, unit.id)
    options.signal?.throwIfAborted()
    if (!unit.source) return []
    const controller = new AbortController()
    const signal = options.signal ? AbortSignal.any([options.signal, controller.signal]) : controller.signal
    const revision = unit.revision, user = this.commands.currentUserId
    unit.tasks.add(controller)
    try {
      const reports = await runNativePdf(this.nativeWorker(unit.id), unit.id, revision,
        { type: 'signatures', source: unit.source, sourcePassword: this.credentials.get(unit),
          authorityPins: this.commands.pdfTrustedAuthorityFingerprints, supplemental: this.commands.pdfAuthorityCertificates }, { ...options, signal })
      signal.throwIfAborted()
      this.assert(unit, 'view')
      this.assertCommandAvailable(PDF_COMMANDS.inspectSignatures, unit.id)
      if (unit.revision !== revision || this.commands.currentUserId !== user) throw cancelPdfTask()
      const check = () => {
        signal.throwIfAborted()
        this.assert(unit, 'view')
        this.assertCommandAvailable(PDF_COMMANDS.inspectSignatures, unit.id)
        if (unit.revision !== revision || this.commands.currentUserId !== user) throw cancelPdfTask()
      }
      const verified = await checkPdfRevocation(applyPdfSignerPins(reports, this.commands.pdfTrustedSignerFingerprints,
        undefined, this.commands.pdfTrustedAuthorityFingerprints, this.commands.pdfBlockedCertificateFingerprints),
        this.commands.pdfRevocationProvider, signal, check)
      check()
      const timed = await checkPdfTimestamps(verified, this.commands.pdfTimestampProvider, signal, check)
      check()
      return timed
    } finally { unit.tasks.delete(controller) }
  }

  layoutContentThroughCommand(unit: PdfUnit, pageId: string, objectId: string,
    options: PdfContentLayoutOptions): Promise<readonly PdfContentRecordLayout[]>
  layoutContentThroughCommand(unit: PdfUnit, pageId: string, objectId: string,
    options: PdfContentAutoFitOptions, mode: 'resizeShape'): Promise<PdfContentAutoFitLayout>
  async layoutContentThroughCommand(unit: PdfUnit, pageId: string, objectId: string,
    options: PdfContentAutoFitOptions, mode?: 'resizeShape'): Promise<readonly PdfContentRecordLayout[] | PdfContentAutoFitLayout> {
    this.assert(unit, 'view')
    const revision = unit.revision, userId = this.commands.currentUserId
    const params = { unitId: unit.id, pageId, objectId, options }
    this.asyncTargets.set(params, { unit, revision, userId })
    try {
      const command = mode === 'resizeShape' ? PDF_COMMANDS.layoutContentAutoFit : PDF_COMMANDS.layoutContent
      const result = await this.commands.executeCommand<typeof params, readonly PdfContentRecordLayout[] | PdfContentAutoFitLayout | false>(command, params)
      if (result === false) throw cancelPdfTask()
      this.assert(unit, 'view')
      if (unit.revision !== revision || userId !== this.commands.currentUserId) throw cancelPdfTask()
      return result
    } finally { this.asyncTargets.delete(params) }
  }

  async readTextThroughCommand(unit: PdfUnit, pageId: string, options: NativePdfTaskOptions): Promise<readonly PdfTextSpan[]> {
    this.assert(unit, 'copy')
    const revision = unit.revision, userId = this.commands.currentUserId
    const params = { unitId: unit.id, pageId, options }
    this.asyncTargets.set(params, { unit, revision, userId })
    try {
      const result = await this.commands.executeCommand<typeof params, readonly PdfTextSpan[] | false>(PDF_COMMANDS.readText, params)
      if (result === false) throw new DOMException('PDF text retrieval cancelled.', 'AbortError')
      this.assert(unit, 'copy')
      if (unit.revision !== revision || userId !== this.commands.currentUserId) throw cancelPdfTask()
      return result
    } finally { this.asyncTargets.delete(params) }
  }

  async executeMenuCommand(studio: OfficeStudio, commandId: string, params: object, assertCurrent: () => void, assertOwner?: () => void): Promise<unknown> {
    if (studio.authority !== this.commands) throw cancelPdfTask()
    const guard = this.menuTargets
    guard.set(params, assertCurrent)
    if (assertOwner) this.menuOwners.set(params, assertOwner)
    try { return await studio.executeCommand<object, unknown>(commandId, params) }
    finally { guard.delete(params); this.menuOwners.delete(params) }
  }

  private readonly menuOwners = new WeakMap<object, () => void>()
  private readonly menuTargets = new WeakMap<object, () => void>()
  captureMenuTarget(params: unknown): (() => void) | undefined {
    return params && typeof params === 'object' ? this.menuTargets.get(params) : undefined
  }

  capture(commandId: string, params: unknown): { unitId: string; assertCurrent(): void } {
    if (!params || typeof params !== 'object' || !('unitId' in params)) {
      throw new TypeError('Invalid PDF command unit.')
    }
    const output = outputCommands.has(commandId) || nativeEditCommands.has(commandId) ? capturePdfOutputRequest(params) : undefined
    const signing = commandId === PDF_COMMANDS.signCopy
    const provider = signing ? officePluginsFor(this.commands).serviceOwner(OFFICE_PLATFORM_SERVICES.pdfSigner) : undefined
    const needsCopy = signing || commandId === PDF_COMMANDS.exportEditableOcr || commandId === PDF_COMMANDS.downloadAs
      && pdfDownloadRequiresCopy(output?.format as PdfDownloadFormat)
    const owner = output && this.menuOwners.get(params)
    const menu = this.captureMenuTarget(params)
    menu?.()
    const copying = commandId === PDF_COMMANDS.copyPage ? pdfPageCopyCommandParts(params) : undefined
    const unitId = copying?.unitId ?? params.unitId
    if (typeof unitId !== 'string') throw new TypeError('Invalid PDF command unit.')
    const target = this.asyncTargets.get(params)
    target?.assertCurrent?.()
    const userId = this.commands.currentUserId
    if (target && (this.units.get(unitId) !== target.unit || target.unit.revision !== target.revision || target.userId !== userId)) {
      throw cancelPdfTask()
    }
    const unit = this.requireUnit(unitId), revision = unit.revision
    const sequenceKey = commandId === PDF_COMMANDS.runSequence || commandId === PDF_COMMANDS.runSequenceAsync ? workbookCommandParamsSignature(pdfSequenceSnapshot(params)) : undefined
    const clipboard = clipboardCommands.has(commandId) ? capturePdfOutputRequest(params, true) : undefined
    const elementParams = commandId === PDF_COMMANDS.changePages || commandId === PDF_COMMANDS.pageNumbers || commandId === PDF_COMMANDS.setFormFieldValue
      || commandId === PDF_COMMANDS.updateLink || commandId === PDF_COMMANDS.addLink || commandId === PDF_COMMANDS.removeLink
      || commandId === PDF_COMMANDS.resetFormFields || commandId === PDF_COMMANDS.clearFormFields
      || commandId === PDF_COMMANDS.addAnnotation || commandId === PDF_COMMANDS.updateAnnotation
      || commandId === PDF_COMMANDS.moveElement || commandId === PDF_COMMANDS.moveAnnotation || commandId === PDF_COMMANDS.removeAnnotation || commandId === PDF_COMMANDS.addContentObject
      || commandId === PDF_COMMANDS.removeContentObjects || commandId === PDF_COMMANDS.updateContentObjects
      || commandId === PDF_COMMANDS.updateContentObject || commandId === PDF_COMMANDS.removeContentObject
      || commandId === PDF_COMMANDS.moveContentObject ? params as Record<string, unknown> : undefined
    const elementKey = elementParams && workbookCommandParamsSignature(elementParams)
    const crop = commandId === PDF_COMMANDS.cropImage ? params as PdfImageCropCommandParams : undefined
    const cropTarget = crop && { ...crop, edges: crop.crop === null ? null : isValidPdfImageCrop(crop.crop) ? [...crop.crop] : undefined }
    if (cropTarget && cropTarget.edges === undefined) throw new RangeError('Invalid PDF image crop.')
    const imageParams = ([PDF_COMMANDS.addImage, PDF_COMMANDS.replaceImage, PDF_COMMANDS.addVisualSignature, PDF_COMMANDS.addImageStamp] as readonly string[]).includes(commandId)
      ? params as Record<string, unknown> : undefined
    const imageValues = imageParams && pdfImageRequestValues(imageParams)
    const inkPageId = (commandId === PDF_COMMANDS.clearInk || commandId === PDF_COMMANDS.paintedBounds) && 'pageId' in params ? params.pageId : undefined
    const action = this.commandCapability(unit, commandId, 'options' in params ? params.options : undefined)
    this.assert(unit, action)
    if (signing) this.assertSigner(unit, provider)
    if (copying || needsCopy) this.assert(unit, 'copy')
    return { unitId, assertCurrent: () => {
      if (output) {
        owner?.()
        this.assertCommandAvailable(commandId, unitId)
        if (signing) this.assertSigner(unit, provider)
        if (needsCopy) this.assert(unit, 'copy')
      }
      this.assert(unit, action)
      target?.assertCurrent?.()
      menu?.()
      output?.assertCurrent()
      clipboard?.assertCurrent()
      if (copying) { this.assert(unit, 'copy'); copying.assertCurrent() }
      if (params.unitId !== unitId || this.commands.currentUserId !== userId || unit.revision !== revision) throw cancelPdfTask()
      if (sequenceKey !== undefined && workbookCommandParamsSignature(pdfSequenceSnapshot(params)) !== sequenceKey) throw cancelPdfTask()
      if (elementParams && workbookCommandParamsSignature(elementParams) !== elementKey) throw cancelPdfTask()
      if (crop && cropTarget && (crop.objectId !== cropTarget.objectId || crop.pageId !== cropTarget.pageId
        || crop.assetId !== cropTarget.assetId || crop.revision !== cropTarget.revision || crop.crop !== cropTarget.crop
        || cropTarget.edges && (!isValidPdfImageCrop(crop.crop) || cropTarget.edges.some((edge, index) => edge !== crop.crop?.[index])))) throw cancelPdfTask()
      if (imageParams && imageValues && pdfImageRequestValues(imageParams).some((value, index) => !Object.is(value, imageValues[index]))) throw cancelPdfTask()
      if ((commandId === PDF_COMMANDS.clearInk || commandId === PDF_COMMANDS.paintedBounds) && (!('pageId' in params) || params.pageId !== inkPageId)) throw cancelPdfTask()
    } }
  }

  captureView(unitId: string): { unitId: string; assertCurrent(): void } {
    const unit = this.requireUnit(unitId)
    const revision = unit.revision, user = this.commands.currentUserId
    const assertCurrent = () => {
      this.assert(unit, 'view')
      if (unit.revision !== revision || this.commands.currentUserId !== user) throw cancelPdfTask()
    }
    assertCurrent()
    return { unitId, assertCurrent }
  }

  private extensionCapabilities(unit: PdfUnit): PdfExtensionCapabilities {
    const view = this.captureView(unit.id)
    const permissions = {} as Record<PdfCapability, boolean>
    for (const capability of ['view', 'edit', 'assemble', 'annotate', 'fill', 'export', 'save', 'copy', 'print'] as const) {
      try { this.assert(unit, capability); permissions[capability] = true }
      catch { permissions[capability] = false }
    }
    const enabled = (id: string) => !this.commands.getCommandDisabledReasons(id, unit.id).length
    const commands = {} as Record<PdfSequenceCommand, boolean>
    for (const id of PDF_SEQUENCE_COMMANDS) commands[id] = permissions[this.commandCapability(unit, id, undefined)] && enabled(id)
      && (id !== PDF_COMMANDS.cropImage || enabled(PDF_COMMANDS.updateContentObject))
      && (id !== PDF_COMMANDS.recognizeText || !!this.commands.pdfOcrFactory && permissions.copy && enabled(PDF_COMMANDS.runSequenceAsync))
    const registry = officePluginsFor(this.commands)
    const host = registry.findService(OFFICE_PLATFORM_SERVICES.pdfFormSubmission)
    const transport = host ?? defaultFormSubmission
    const result: PdfExtensionCapabilities = Object.freeze({ permissions: Object.freeze(permissions), commands: Object.freeze(commands),
      sequenceEnabled: enabled(PDF_COMMANDS.runSequence) && !this.sequences.has(unit) && !unit.recording.value && Object.values(commands).some(Boolean),
      asyncSequenceEnabled: enabled(PDF_COMMANDS.runSequenceAsync) && enabled(PDF_COMMANDS.runSequence)
        && !this.sequences.has(unit) && !unit.recording.value && Object.values(commands).some(Boolean),
      recordingEnabled: permissions.copy && enabled(PDF_COMMANDS.startRecording) && enabled(PDF_COMMANDS.stopRecording)
        && !this.sequences.has(unit) && !unit.recording.value,
      recording: unit.recording.value?.user === this.commands.currentUserId,
      plugins: Object.freeze(registry.installed()), services: Object.freeze({
        pdfSigner: !!registry.findService(OFFICE_PLATFORM_SERVICES.pdfSigner),
        uuidImageResolver: !!registry.findService(OFFICE_PLATFORM_SERVICES.pdfImageResolver),
        ocr: !!registry.findService(OFFICE_PLATFORM_SERVICES.pdfOcr), formSubmission: host ? 'host' as const : 'browser' as const,
        formats: Object.freeze([...transport.formats]), supportsPdfGetBody: transport.supportsPdfGetBody === true,
      }) })
    view.assertCurrent()
    return result
  }

  recordingSources(target: PdfUnit): readonly PdfRecordingSource[] {
    this.assert(target, 'view')
    const result: PdfRecordingSource[] = []
    const identity = this.replayTargets.get(target) ?? {}
    this.replayTargets.set(target, identity)
    for (const source of this.units.values()) {
      const take = this.takes.get(source)
      if (!take || source === target) continue
      try {
        this.assert(source, 'view')
        this.assert(source, 'copy')
        this.assertCommandAvailable(PDF_COMMANDS.stopRecording, source.id)
      } catch { continue }
      if (this.takes.get(source) !== take) continue
      const descriptor = Object.freeze({ unitId: source.id, name: source.name, revision: source.revision,
        ...recordingReferences(take.steps, take.pages, take.fields), stepCount: take.steps.length })
      this.sources.set(descriptor, { token: take.token, target: identity, revision: source.revision, targetRevision: target.revision })
      result.push(descriptor)
    }
    return result
  }

  async replayFrom(unit: PdfUnit, descriptor: PdfRecordingSource, mapping: PdfRecordingMapping, signal?: AbortSignal) {
    const context = this.sources.get(descriptor)
    if (!context || context.target !== this.replayTargets.get(unit) || signal?.aborted) throw cancelPdfTask()
    const source = this.requireUnit(descriptor.unitId), take = this.takes.get(source)
    if (!take || context.token !== take.token) throw cancelPdfTask()
    const { revision } = context, user = this.commands.currentUserId, before = unit.revision
    const assertCurrent = () => {
      this.assert(source, 'view')
      this.assert(source, 'copy')
      this.assertCommandAvailable(PDF_COMMANDS.stopRecording, source.id)
      if (signal?.aborted || source.revision !== revision || this.takes.get(source) !== take || user !== this.commands.currentUserId
        || this.units.get(source.id) !== source || this.units.get(unit.id) !== unit) throw cancelPdfTask()
    }
    assertCurrent()
    this.assert(unit, 'view')
    if (context.targetRevision !== before || unit.revision !== before || user !== this.commands.currentUserId) throw cancelPdfTask()
    const { steps, images } = mapPdfRecording(take, mapping, unit.pages, this.formFields(unit), pdfRecordId, (pageId, layer) => {
      if (layer === 'link') return this.links(unit, pageId)
      if (layer === 'annotation') return this.annotations(unit, pageId).filter(item => !item.readOnly && !item.locked && item.visible !== false)
      return this.contentObjects(unit, pageId).filter(item => !item.locked && item.visible !== false)
        .map(item => ({ id: item.id, assetId: item.image?.assetId }))
    })
    for (const step of steps) {
      this.assertCommandAvailable(step.id, unit.id)
      this.assert(unit, this.commandCapability(unit, step.id, undefined))
    }
    for (const record of images.values()) {
      this.assert(unit, 'copy')
      this.assertCommandAvailable(record.kind === 'replacement' ? PDF_COMMANDS.replaceImage
        : record.kind === 'image' ? PDF_COMMANDS.addImage : PDF_COMMANDS.addImageStamp, unit.id)
      if (unit.imageAssets.has(record.asset.id)) throw cancelPdfTask()
    }
    assertCurrent()
    if (before !== unit.revision) throw cancelPdfTask()
    const request = pdfSequenceSnapshot({ unitId: unit.id, steps })
    this.crossReplays.set(request, { images, assertCurrent })
    const lifetime = new AbortController()
    source.tasks.add(lifetime)
    try {
      const combined = signal ? AbortSignal.any([lifetime.signal, signal]) : lifetime.signal
      return await this.sequenceThroughCommand(unit, request, combined)
    } finally {
      source.tasks.delete(lifetime)
      this.crossReplays.delete(request)
    }
  }

  private readonly sequenceSignals = new WeakMap<PdfSequenceRequest, AbortSignal>()
  async sequenceThroughCommand(unit: PdfUnit, request: PdfSequenceRequest, signal?: AbortSignal): Promise<PdfSequenceResult> {
    if (signal?.aborted) throw cancelPdfTask()
    if (signal) this.sequenceSignals.set(request, signal)
    this.asyncTargets.set(request, { unit, userId: this.commands.currentUserId, revision: unit.revision })
    try {
      return await this.commands.executeCommand<PdfSequenceRequest, PdfSequenceResult | false>(PDF_COMMANDS.runSequenceAsync, request)
        || { result: false, index: -1 }
    } finally {
      this.asyncTargets.delete(request)
      this.sequenceSignals.delete(request)
    }
  }

  private *sequenceSteps({ unitId, steps }: PdfSequenceRequest, cooperative: boolean, assertOwner?: () => void,
    signal?: AbortSignal, cross?: CrossPdfReplay): Generator<void | Promise<void>, PdfSequenceResult, void> {
    const unit = this.requireUnit(unitId), user = this.commands.currentUserId
    if (this.sequences.has(unit) || unit.recording.value) throw new Error('A PDF sequence is running or being recorded.')
    const ocrIndex = steps.findIndex(step => step.id === PDF_COMMANDS.recognizeText)
    const ocrOwner = ocrIndex < 0 ? undefined : officePluginsFor(this.commands).serviceOwner(OFFICE_PLATFORM_SERVICES.pdfOcr)
    if (ocrIndex >= 0 && (!cooperative || !this.commands.pdfOcrFactory)) return { result: false, index: ocrIndex }
    this.sequences.add(unit)
    try {
      if (signal?.aborted) throw cancelPdfTask()
      this.assertCommandAvailable(PDF_COMMANDS.runSequence, unitId)
      cross?.assertCurrent()
      const images = cross ? cross.images : this.takes.get(unit)?.images
      const checkedImages = new Set<string>()
      const bindings = new PdfSequenceBindings()
      const currentHost = this.workbench.prepareSequence(unitId)
      if (!currentHost) return { result: false, index: -1 }
      let expected = unit.revision
      for (const [index, step] of steps.entries()) {
        try {
          if (cooperative && index) yield
          const revision = expected
          const sourceId = step.id === PDF_COMMANDS.addContentObject ? step.params.input?.image?.assetId
            : step.id === PDF_COMMANDS.updateContentObject ? step.params.replacementAssetId
            : step.id === PDF_COMMANDS.addAnnotation ? step.params.input?.stampImageAssetId : undefined
          const record = sourceId ? images?.get(sourceId) : undefined
          const resource = record?.asset
          const assertStep = () => {
            if (signal?.aborted) throw cancelPdfTask()
            assertOwner?.()
            cross?.assertCurrent()
            if (cooperative) this.assertCommandAvailable(PDF_COMMANDS.runSequenceAsync, unitId)
            this.assertCommandAvailable(PDF_COMMANDS.runSequence, unitId)
            this.assertCommandAvailable(step.id, unitId)
            if (step.id === PDF_COMMANDS.recognizeText) {
              this.assert(unit, 'copy')
              this.assert(unit, 'edit')
              if (officePluginsFor(this.commands).serviceOwner(OFFICE_PLATFORM_SERVICES.pdfOcr) !== ocrOwner) throw cancelPdfTask()
            }
            if (resource) {
              this.assert(unit, 'copy')
              this.assertCommandAvailable(record?.kind === 'replacement' ? PDF_COMMANDS.replaceImage
                : step.id === PDF_COMMANDS.addAnnotation ? PDF_COMMANDS.addImageStamp : PDF_COMMANDS.addImage, unitId)
              const existing = unit.imageAssets.get(resource.id)
              if (!cross && this.takes.get(unit)?.images !== images || existing && existing.blob !== resource.blob) throw cancelPdfTask()
            }
            if (!currentHost() || user !== this.commands.currentUserId || unit.revision !== revision || this.units.get(unitId) !== unit) throw cancelPdfTask()
          }
          this.assert(unit, 'view')
          assertStep()
          if (cooperative && record && resource && !checkedImages.has(resource.id)) {
            const controller = new AbortController()
            const taskSignal = signal ? AbortSignal.any([controller.signal, signal]) : controller.signal
            unit.tasks.add(controller)
            try {
              yield this.inspectImageSource(unit, resource.blob, revision, { signal: taskSignal }, assertStep).then(info => {
                if (info.format !== resource.format || record.kind !== 'stamp'
                  && (record.width !== info.width || record.height !== info.height)) {
                  throw new TypeError('录制图片的格式或尺寸发生变化。')
                }
              })
              taskSignal.throwIfAborted()
              this.assert(unit, 'view')
              assertStep()
              checkedImages.add(resource.id)
            } finally {
              unit.tasks.delete(controller)
            }
          }
          const params = bindings.prepare(step, unitId, () => pdfRecordId('pdf-page'))
          if (step.id === PDF_COMMANDS.recognizeText && 'languages' in params) {
            const options: PdfOcrOptions = Object.freeze({ pageIds: Object.freeze([...params.pageIds]), dpi: params.dpi,
              languages: Object.freeze([...params.languages]), signal })
            this.recognitionGuards.set(options, assertStep)
            try {
              yield this.ocrThroughCommand(unit, options).then(ok => {
                if (!ok || unit.revision !== revision + 1 || user !== this.commands.currentUserId
                  || this.units.get(unitId) !== unit || signal?.aborted) throw cancelPdfTask()
              })
            } finally { this.recognitionGuards.delete(options) }
            expected++
            continue
          }
          if (record && ('input' in params || 'replacementAssetId' in params)) {
            this.replayImages.set(params, { unit, pageId: params.pageId, record, check: assertStep })
          }
          this.menuTargets.set(params, assertStep)
          this.stepGuards.set(unit, assertStep)
          try {
            const result = this.commands.executeCommandSync<unknown, unknown>(step.id, params)
            if (!result) return { result: false, index }
            bindings.accept(step, result)
          } finally {
            this.replayImages.delete(params)
            this.stepGuards.delete(unit)
            this.menuTargets.delete(params)
          }
          if (this.units.get(unitId) !== unit || this.commands.currentUserId !== user || unit.revision !== revision + 1) throw cancelPdfTask()
          expected++
        } catch (error) { return { result: false, index, error } }
      }
      return { result: true, index: -1 }
    } finally { this.sequences.delete(unit) }
  }

  private commandCapability(unit: PdfUnit, commandId: string, options: unknown): PdfCapability {
    switch (commandId) {
      case PDF_COMMANDS.export:
        return options && typeof options === 'object' ? pdfOutputCapability(options) : 'save'
      case PDF_COMMANDS.signCopy:
      case PDF_COMMANDS.sanitize:
      case PDF_COMMANDS.downloadAs:
      case PDF_COMMANDS.exportEditableOcr:
      case PDF_COMMANDS.protect:
      case PDF_COMMANDS.removeProtection:
        return 'export'
      case PDF_COMMANDS.print: return 'print'
      case PDF_COMMANDS.startRecording:
      case PDF_COMMANDS.stopRecording:
      case PDF_COMMANDS.readText:
      case PDF_COMMANDS.copyContentObjects:
      case PDF_COMMANDS.copyContentObject: return 'copy'
      case PDF_COMMANDS.cancelRecording:
      case PDF_COMMANDS.runSequence:
      case PDF_COMMANDS.runSequenceAsync:
      case PDF_COMMANDS.extensionCapabilities:
      case PDF_COMMANDS.search:
      case PDF_COMMANDS.paintedBounds:
      case PDF_COMMANDS.layoutContent:
      case PDF_COMMANDS.layoutContentAutoFit:
      case PDF_COMMANDS.inspectSignatures:
      case PDF_COMMANDS.followLink: return 'view'
      case PDF_COMMANDS.changePages:
      case PDF_COMMANDS.appendPages:
      case PDF_COMMANDS.copyPage:
      case PDF_COMMANDS.editOutline: return 'assemble'
      case PDF_COMMANDS.addImageStamp:
      case PDF_COMMANDS.addAnnotation:
      case PDF_COMMANDS.updateAnnotation:
      case PDF_COMMANDS.moveAnnotation:
      case PDF_COMMANDS.removeAnnotation:
      case PDF_COMMANDS.clearInk: return 'annotate'
      case PDF_COMMANDS.setFormFieldValue:
      case PDF_COMMANDS.submitForm:
      case PDF_COMMANDS.resetFormFields:
      case PDF_COMMANDS.clearFormFields: return 'fill'
      case PDF_COMMANDS.undo: return unit.before.at(-1)?.action ?? 'edit'
      case PDF_COMMANDS.redo: return unit.after.at(-1)?.action ?? 'edit'
      default: return 'edit'
    }
  }

  close(id: string): boolean {
    const opening = this.opening.get(id)
    opening?.abort(cancelPdfTask())
    if (opening) this.opening.delete(id)
    for (const factories of [this.nativeWorkers, this.thumbnailWorkers]) {
      const worker = factories.get(id)
      if (worker) { disposeNativePdfWorkerFactory(worker); factories.delete(id) }
    }
    const unit = this.units.get(id)
    if (!unit) return !!opening
    unit.recording.value = undefined
    this.takes.delete(unit)
    this.units.delete(id)
    clearPdfSessionClipboard(this.commands, id)
    this.workbench.close(id)
    for (const listener of unit.closeListeners) {
      try { listener() } catch (reason) { this.commands.reportObserverError('CommandExecuted', reason) }
    }
    unit.closeListeners.clear()
    unit.writeGuards.clear()
    unit.formGuards.clear()
    this.cancelTasks(unit)
    this.credentials.get(unit)?.fill(0)
    this.credentials.delete(unit)
    if (this.active.value === id) this.active.value = Array.from(this.units.keys()).at(-1)
    this.notify(unit)
    unit.listeners.clear()
    Object.assign(unit, inspectedState(null, []))
    unit.before.length = 0
    unit.after.length = 0
    return true
  }

  providePermission(id: string, provider: PdfPermissionProvider): Disposable {
    const unit = this.requireUnit(id)
    if (typeof provider !== 'function') throw new TypeError('Invalid PDF permission provider.')
    const entry: PdfPermissionProvider = context => provider(context)
    unit.permissions.add(entry)
    this.permissionChanged(unit)
    return { dispose: () => { if (unit.permissions.delete(entry)) this.permissionChanged(unit) } }
  }

  refreshPermission(id: string): void { this.permissionChanged(this.requireUnit(id)) }

  private permissionChanged(unit: PdfUnit): void {
    unit.permissionRevision++
    clearPdfSessionClipboard(this.commands, unit.id)
    unit.recording.value = undefined
    this.takes.delete(unit)
    this.cancelTasks(unit)
    this.notify(unit)
  }

  subscribe(unit: PdfUnit, listener: () => void): Disposable {
    this.assert(unit, 'view')
    if (typeof listener !== 'function') throw new TypeError('Invalid PDF listener.')
    const entry = () => listener()
    unit.listeners.add(entry)
    return { dispose: () => { unit.listeners.delete(entry) } }
  }

  links(unit: PdfUnit, pageId: string): readonly PdfPageLink[] {
    this.assert(unit, 'view')
    const index = unit.pages.findIndex(page => page.id === pageId)
    const page = unit.pages[index]
    if (!page) return []
    const result: PdfPageLink[] = []
    const resolve = (action: PdfLinkAction): Pick<PdfPageLink, 'target' | 'navigation'> => {
      if (action.kind !== 'named') return { target: action }
      const name: PdfNamedNavigation = action.name
      const position = name === 'first' ? 0 : name === 'last' ? unit.pages.length - 1
        : name === 'next' ? Math.min(index + 1, unit.pages.length - 1) : Math.max(index - 1, 0)
      return { navigation: name, target: { kind: 'page', pageId: unit.pages[position]!.id } }
    }
    const edits = new Map(page.links?.map(link => [link.id, link] as const))
    const removed = new Set(page.removedLinks)
    for (const link of page.sourceIndex === null ? [] : unit.links.get(page.sourceIndex) ?? []) {
      const replacement = edits.get(link.id)
      if (removed.has(link.id) && !replacement) continue
      const geometry = translatedPdfLinkGeometry(link.bounds, replacement?.bounds ?? link.bounds, link.quads, page.rotation, link.unclippedBounds)
      if (replacement) edits.delete(link.id)
      if (replacement && !replacement.preserveSourceTarget) {
        const target = replacement.target
        if (target.kind !== 'page' || unit.pages.some(page => page.id === target.pageId)) {
          result.push({ id: link.id, ...geometry, ...resolve(target) })
        }
        continue
      }
      const target = link.target
      if (target.kind === 'uri') {
        const url = normalizedPdfUri(target.url, target.baseUrl)
        if (url) result.push({ id: link.id, ...geometry, target: { kind: 'uri', url } })
        continue
      }
      if (target.kind === 'named') {
        result.push({ id: link.id, ...geometry, ...resolve(target) })
        continue
      }
      const pageId = unit.pages.find(page => page.sourceIndex === target.sourceIndex)?.id
      if (pageId) result.push({ id: link.id, ...geometry, target: { kind: 'page', pageId,
        ...(target.kind === 'page' && target.destination !== undefined ? { destination: normalizePdfDestination(target.destination) } : {}) } })
    }
    for (const link of edits.values()) {
      const target = link.target
      if (target.kind === 'page' && !unit.pages.some(page => page.id === target.pageId)) continue
      result.push({ id: link.id, rectangle: rotatedLinkRectangle(link.bounds, page.rotation), ...resolve(target) })
    }
    return result
  }

  private addLink(unit: PdfUnit, pageId: string, rectangle: PdfRectangle, target: PdfLinkAction): string {
    this.assert(unit, 'edit')
    const revision = unit.revision, sourcePages = unit.pages
    const page = unit.pages.find(page => page.id === pageId)
    if (!page) throw new RangeError('PDF link page not found.')
    const normalized = normalizePdfLinkTarget(target)
    if (normalized.kind === 'page' && !unit.pages.some(page => page.id === normalized.pageId)) throw new RangeError('PDF link target page not found.')
    const edited = unit.pages.reduce((count, page) => count + (page.links?.length ?? 0) + (page.removedLinks?.length ?? 0), 0)
    if (edited >= MAX_AUTHORED_LINKS) throw new RangeError('PDF edit link limit exceeded.')
    const occupied = new Set(unit.pages.flatMap(page => (page.links ?? []).map(link => link.id)))
    for (const links of unit.links.values()) for (const link of links) occupied.add(link.id)
    let id: string
    do { id = pdfRecordId('office-link') } while (occupied.has(id))
    const link = Object.freeze({ id, target: normalized, bounds: pdfLinkBounds(rectangle, page.rotation) })
    this.assert(unit, 'edit')
    if (revision !== unit.revision) throw cancelPdfTask()
    this.commitPages(unit, sourcePages.map(candidate => candidate === page
      ? { ...page, links: Object.freeze([...(page.links ?? []), link]) } : candidate))
    return id
  }

  private updateLink(unit: PdfUnit, pageId: string, linkId: string, target?: PdfLinkAction, position?: Pick<PdfRectangle, 'x' | 'y'>): boolean {
    this.assert(unit, 'edit')
    const revision = unit.revision, sourcePages = unit.pages
    const page = sourcePages.find(candidate => candidate.id === pageId)
    if (!page) return false
    const existing = this.links(unit, pageId).find(link => link.id === linkId)
    if (!existing) return false
    if (target === undefined && position === undefined) throw new TypeError('Missing PDF link update.')
    const action: PdfLinkAction = existing.navigation ? { kind: 'named', name: existing.navigation } : existing.target
    const normalized = normalizePdfLinkTarget(target === undefined ? action : target)
    const native = page.sourceIndex === null ? undefined : unit.links.get(page.sourceIndex)?.find(link => link.id === linkId)
    const current = page.links?.find(link => link.id === linkId)?.bounds ?? native?.bounds
    if (!current) return false
    const bounds = position === undefined ? undefined : pdfLinkPositionBounds(native?.bounds ?? current, current, page.rotation, position, native?.unclippedBounds)
    const moved = !!bounds && !!pdfLinkTranslation(current, bounds)
    if (normalized.kind === 'page' && !sourcePages.some(page => page.id === normalized.pageId)) throw new RangeError('PDF link target page not found.')
    if (!moved && (normalized.kind === 'named' && existing.navigation === normalized.name
      || !existing.navigation && existing.target.kind === 'page' && normalized.kind === 'page' && existing.target.pageId === normalized.pageId
      && JSON.stringify(existing.target.destination) === JSON.stringify(normalized.destination)
      || existing.target.kind === 'uri' && normalized.kind === 'uri' && existing.target.url === normalized.url)) return false
    let links = page.links?.slice() ?? []
    let removedLinks = page.removedLinks
    const authored = links.find(link => link.id === linkId)
    if (authored) {
      const next = Object.freeze({ id: linkId, bounds: moved && bounds ? bounds : authored.bounds, target: normalized,
        ...(target === undefined && authored.preserveSourceTarget && { preserveSourceTarget: true as const }) })
      links = links.map(link => link === authored ? next : link)
    } else {
      if (!native) return false
      const edited = sourcePages.reduce((count, page) => count + (page.links?.length ?? 0) + (page.removedLinks?.length ?? 0), 0)
      if (edited + 2 > MAX_AUTHORED_LINKS) throw new RangeError('PDF edit link limit exceeded.')
      const original = Object.freeze([...native.bounds]) as PdfAuthoredLink['bounds']
      links.push(Object.freeze({ id: linkId, bounds: moved && bounds ? bounds : original, target: normalized,
        ...(target === undefined && { preserveSourceTarget: true as const }) }))
      removedLinks = Object.freeze([...(removedLinks ?? []), linkId])
    }
    this.assert(unit, 'edit')
    if (revision !== unit.revision) throw cancelPdfTask()
    this.commitPages(unit, sourcePages.map(candidate => candidate === page ? { ...page, links: Object.freeze(links), removedLinks } : candidate))
    return true
  }

  private removeLink(unit: PdfUnit, pageId: string, linkId: string): boolean {
    this.assert(unit, 'edit')
    const page = unit.pages.find(page => page.id === pageId)
    if (!page) return false
    let next: PdfPage
    if (page.links?.some(link => link.id === linkId)) {
      next = { ...page, links: Object.freeze(page.links.filter(link => link.id !== linkId)) }
    } else if (page.sourceIndex !== null && !page.removedLinks?.includes(linkId)
      && unit.links.get(page.sourceIndex)?.some(link => link.id === linkId)) {
      const edited = unit.pages.reduce((count, page) => count + (page.links?.length ?? 0) + (page.removedLinks?.length ?? 0), 0)
      if (edited >= MAX_AUTHORED_LINKS) throw new RangeError('PDF edit link limit exceeded.')
      next = { ...page, removedLinks: Object.freeze([...(page.removedLinks ?? []), linkId]) }
    } else return false
    this.commitPages(unit, unit.pages.map(candidate => candidate === page ? next : candidate))
    return true
  }

  annotations(unit: PdfUnit, pageId: string): readonly PdfAnnotation[] {
    this.assert(unit, 'view')
    const page = unit.pages.find(candidate => candidate.id === pageId)
    if (!page) return []
    return visibleAnnotations(page, this.nativeAnnotations(unit, page))
  }

  private nativeAnnotations(unit: PdfUnit, page: PdfPage): readonly NativePdfAnnotation[] {
    return page.sourceIndex === null ? [] : unit.annotations.get(page.sourceIndex) ?? []
  }

  private reservedElementIds(unit: PdfUnit, page: PdfPage, objects: readonly PdfContentObject[]): Set<string> {
    const ids = new Set(objects.map(object => object.id))
    for (const annotation of this.nativeAnnotations(unit, page)) ids.add(annotation.id)
    for (const annotation of page.annotations ?? []) ids.add(annotation.id)
    for (const removed of page.removedAnnotations ?? []) ids.add(removed)
    return ids
  }

  private addAnnotation(unit: PdfUnit, pageId: string, input: PdfAnnotationInput, insertion?: PdfContentObjectInsertion,
    stampAsset?: PdfContentImageAsset, beforePublish?: () => void): string {
    this.assert(unit, 'annotate')
    const revision = unit.revision, pages = unit.pages
    const page = pages.find(candidate => candidate.id === pageId)
    if (!page) throw new RangeError('PDF annotation page not found.')
    const native = this.nativeAnnotations(unit, page)
    const normalized = normalizeAnnotation(input?.kind === PdfAnnotationType.STAMP && input.stampName === undefined
      ? { ...input, stampName: 'SB_Draft' } : input)
    if (normalized.stampName === PDF_CUSTOM_IMAGE_STAMP) {
      if (!stampAsset || normalized.stampImageAssetId !== stampAsset.id) throw new TypeError('Use addImageStamp to attach an image.')
    } else if (normalized.kind === PdfAnnotationType.STAMP && normalized.stampName === PDF_CUSTOM_TEXT_STAMP) {
      if (!validPdfStampText(normalized.content)) throw new TypeError('自定义图章需要 1 至 127 个字符的单行文字。')
    } else if (normalized.kind === PdfAnnotationType.STAMP && !isPdfBuiltinStamp(normalized.stampName)) throw new TypeError('Unknown PDF stamp preset.')
    if (normalized.parentId) {
      const parent = visibleAnnotations(page, native).find(annotation => annotation.id === normalized.parentId)
      if (!parent || parent.locked || parent.readOnly || parent.visible === false || normalized.reviewState !== undefined && parent.parentId) throw new RangeError('PDF annotation parent not found.')
    }
    const ids = this.reservedElementIds(unit, page, storedContentObjects(page, this.nativeContentObjects(unit, page)))
    let id = insertion?.id
    if (id !== undefined && (!validAnnotationId(id) || ids.has(id))) throw new TypeError('Invalid or duplicate PDF annotation ID.')
    if (id === undefined) {
      do { id = pdfRecordId('office-annotation') } while (ids.has(id))
    }
    const annotations = [...(page.annotations ?? [])]
    const ordered = visibleAnnotations(page, native).map(item => item.id)
    const index = insertion?.index ?? ordered.length
    if (!Number.isSafeInteger(index) || index < 0 || index > ordered.length) throw new RangeError('Invalid PDF annotation index.')
    const reorder = normalized.reviewState === undefined && (page.annotationOrder?.length || index !== ordered.length)
    if (reorder) ordered.splice(index, 0, id)
    annotations.push(Object.freeze({ ...normalized, id, rotation: page.rotation }))
    const next = pages.map(candidate => candidate === page
      ? { ...page, annotations: Object.freeze(annotations), ...(reorder ? { annotationOrder: Object.freeze(ordered) } : {}) } : candidate)
    validateAnnotationEdits(next)
    this.assert(unit, 'annotate')
    if (revision !== unit.revision || pages !== unit.pages) throw cancelPdfTask()
    if (stampAsset) {
      const assets = new Map(unit.imageAssets).set(stampAsset.id, stampAsset)
      contentImageAssets(next, assets)
      this.commitContent(unit, { ...capturePdfContent(unit), pages: adoptPages(next), imageAssets: assets }, 'annotate', beforePublish)
    } else this.commitPages(unit, next, 'annotate')
    return id
  }

  private updateAnnotation(unit: PdfUnit, pageId: string, id: string, patch: Partial<PdfAnnotationInput>): boolean {
    this.assert(unit, 'annotate')
    const revision = unit.revision, pages = unit.pages
    const page = pages.find(candidate => candidate.id === pageId)
    if (!page || !patch || typeof patch !== 'object') return false
    const native = this.nativeAnnotations(unit, page)
    const visible = visibleAnnotations(page, native)
    const previous = visible.find(annotation => annotation.id === id)
    if (!previous || previous.readOnly) return false
    const keys = Object.keys(patch)
    const stateOnly = keys.every(key => key === 'visible' || key === 'locked')
    if (previous.locked && !stateOnly) return false
    if (keys.some(key => (key === 'visible' || key === 'locked') && typeof patch[key] !== 'boolean')) {
      throw new TypeError('Invalid PDF annotation state.')
    }
    if (stateOnly && (patch.visible ?? previous.visible ?? true) === (previous.visible ?? true)
      && (patch.locked ?? previous.locked ?? false) === (previous.locked ?? false)) return false
    if (('stampImageAssetId' in patch && patch.stampImageAssetId !== previous.stampImageAssetId)
      || (patch.kind !== undefined && patch.kind !== previous.kind)
      || ('parentId' in patch && patch.parentId !== previous.parentId) || patch.reviewState !== undefined) {
      throw new TypeError('PDF annotation type, reply identity and review records cannot change.')
    }
    // An explicit replacement of native points supersedes any prior editing frame.
    const resetFrame = !('frame' in patch) && ('bounds' in patch || 'quads' in patch || 'strokes' in patch)
    const mentions = !('mentions' in patch) && typeof patch.content === 'string'
      ? retainPdfMentions(previous.content, patch.content, previous.mentions) : 'mentions' in patch ? patch.mentions : previous.mentions
    const replaceImageStamp = previous.stampName === PDF_CUSTOM_IMAGE_STAMP && patch.stampName !== undefined && patch.stampName !== previous.stampName
    const normalized = normalizeAnnotation({ ...previous, ...patch, mentions, ...(resetFrame ? { frame: undefined } : {}),
      ...(replaceImageStamp && { stampImageAssetId: undefined }) })
    if (previous.stampName === PDF_CUSTOM_IMAGE_STAMP && !replaceImageStamp
      && (normalized.color.some((channel, i) => channel !== previous.color[i]) || normalized.lineWidth !== previous.lineWidth
        || (!previous.stampImageAssetId && normalized.opacity !== previous.opacity))) {
      throw new TypeError('Cannot change the embedded PDF image stamp appearance.')
    }
    if (previous.noteTransformable === false && (normalized.frame?.angle || normalized.frame?.flipX || normalized.frame?.flipY)) {
      throw new RangeError('Unsupported PDF note appearance.')
    }
    if (previous.stampTransformable === false && normalized.stampName === previous.stampName
      && (normalized.frame?.angle || normalized.frame?.flipX || normalized.frame?.flipY)) {
      throw new RangeError('Missing or invalid PDF stamp appearance.')
    }
    if (normalized.kind === PdfAnnotationType.STAMP && normalized.stampName === PDF_CUSTOM_TEXT_STAMP) {
      if (!validPdfStampText(normalized.content)) throw new TypeError('自定义图章需要 1 至 127 个字符的单行文字。')
    } else if (normalized.kind === PdfAnnotationType.STAMP && normalized.stampName !== previous.stampName && !isPdfBuiltinStamp(normalized.stampName)) {
      throw new TypeError('Unknown PDF stamp preset.')
    }
    const updated: PdfAuthoredAnnotation = Object.freeze({ ...normalized, id, rotation: page.rotation })
    if (JSON.stringify(normalized) === JSON.stringify(normalizeAnnotation(previous))) return false
    const replacement = withAnnotationReplacement(page, native, updated)
    const next = pages.map(candidate => candidate === page ? replacement : candidate)
    validateAnnotationEdits(next)
    this.assert(unit, 'annotate')
    if (revision !== unit.revision || pages !== unit.pages) throw cancelPdfTask()
    this.commitPages(unit, next, 'annotate')
    return true
  }

  private moveElement(unit: PdfUnit, pageId: string, layer: PdfElementLayer, id: string, index: number): boolean {
    const revision = unit.revision, pages = unit.pages
    const available = () => {
      this.assertCommandAvailable(PDF_COMMANDS.moveElement, unit.id)
      this.assertCommandAvailable(layer === 'content' ? PDF_COMMANDS.moveContentObject : PDF_COMMANDS.moveAnnotation, unit.id)
    }
    available()
    this.assert(unit, 'edit')
    this.assert(unit, 'annotate')
    const page = pages.find(candidate => candidate.id === pageId)
    if (!page) return false
    const objects = storedContentObjects(page, this.nativeContentObjects(unit, page))
    const annotations = visibleAnnotations(page, this.nativeAnnotations(unit, page))
    const slots = pdfElementSlots(page.elementStack, objects, annotations)
    const from = slots.findIndex(item => item.layer === layer && item.id === id)
    if (from < 0 || !Number.isSafeInteger(index) || index < 0 || index >= slots.length || from === index) return false
    const moving = slots.splice(from, 1)[0]!
    slots.splice(index, 0, moving)
    const byId = new Map(objects.map(object => [object.id, object]))
    const annotation = annotations.find(item => item.id === id)
    if (layer === 'content' ? byId.get(id)?.locked : annotation?.locked || annotation?.readOnly) return false
    const elementStack = pdfElementStack(slots)
    if (page.elementStack === elementStack) return false
    const ordered = slots.filter(item => item.layer === 'content').map(item => byId.get(item.id)!)
    const annotationOrder = slots.filter(item => item.layer === 'annotation').map(item => item.id)
    const { elementStack: _priorStack, ...updated } = this.withContentObjects(unit, page, ordered)
    const replacement = { ...updated, ...(elementStack ? { elementStack } : {}), annotationOrder: Object.freeze(annotationOrder) }
    const next = pages.map(candidate => candidate === page ? replacement : candidate)
    validateContentObjectEdits(next)
    validateAnnotationEdits(next)
    this.assert(unit, 'edit')
    this.assert(unit, 'annotate')
    if (revision !== unit.revision || pages !== unit.pages) throw cancelPdfTask()
    this.commitPages(unit, next, 'edit', available, true)
    return true
  }

  private moveAnnotation(unit: PdfUnit, pageId: string, id: string, index: number): boolean {
    this.assert(unit, 'annotate')
    const revision = unit.revision, pages = unit.pages
    const page = pages.find(candidate => candidate.id === pageId)
    if (!page) return false
    const entries = visibleAnnotations(page, this.nativeAnnotations(unit, page))
    const from = entries.findIndex(item => item.id === id)
    if (from < 0 || entries[from]!.locked || entries[from]!.readOnly || !Number.isSafeInteger(index)
      || index < 0 || index >= entries.length || index === from) return false
    const order = entries.map(item => item.id)
    order.splice(from, 1)
    order.splice(index, 0, id)
    const next = pages.map(candidate => candidate === page ? { ...page, annotationOrder: Object.freeze(order) } : candidate)
    validateAnnotationEdits(next)
    this.assert(unit, 'annotate')
    if (revision !== unit.revision || pages !== unit.pages) throw cancelPdfTask()
    this.commitPages(unit, next, 'annotate')
    return true
  }

  private removeAnnotation(unit: PdfUnit, pageId: string, id: string): boolean {
    this.assert(unit, 'annotate')
    const revision = unit.revision, pages = unit.pages
    const page = pages.find(candidate => candidate.id === pageId)
    if (!page) return false
    const native = this.nativeAnnotations(unit, page)
    const visible = visibleAnnotations(page, native)
    if (!visible.some(annotation => annotation.id === id)) return false
    const removedThread = annotationThread([...(page.annotations ?? []), ...visible], id)
    if (visible.some(item => removedThread.has(item.id) && (item.locked || item.readOnly))) return false
    const removed = new Set(page.removedAnnotations)
    for (const annotation of native) if (removedThread.has(annotation.id)) removed.add(annotation.id)
    const annotations = (page.annotations ?? []).filter(annotation => !removedThread.has(annotation.id))
    const next = pages.map(candidate => candidate === page
      ? { ...page, ...(page.annotationOrder && { annotationOrder: Object.freeze(page.annotationOrder.filter(key => !removedThread.has(key))) }),
        annotations: Object.freeze(annotations), removedAnnotations: Object.freeze([...removed]) } : candidate)
    validateAnnotationEdits(next)
    this.assert(unit, 'annotate')
    if (revision !== unit.revision || pages !== unit.pages) throw cancelPdfTask()
    this.commitPages(unit, next, 'annotate')
    return true
  }

  hasAuthoredInk(unit: PdfUnit, pageId: string): boolean {
    this.assert(unit, 'view')
    const page = unit.pages.find(candidate => candidate.id === pageId)
    return !!page && authoredPdfInkIds(page, this.nativeAnnotations(unit, page)).length > 0
  }

  private clearInk(unit: PdfUnit, pageId: string): boolean {
    this.assert(unit, 'annotate')
    const revision = unit.revision, pages = unit.pages
    const page = pages.find(candidate => candidate.id === pageId)
    if (!page) return false
    const ids = authoredPdfInkIds(page, this.nativeAnnotations(unit, page))
    if (!ids.length) return false
    const removed = annotationThread(page.annotations ?? [], ids)
    if (page.annotations?.some(item => removed.has(item.id) && item.locked)) return false
    const annotations = Object.freeze((page.annotations ?? []).filter(annotation => !removed.has(annotation.id)))
    const next = pages.map(candidate => candidate === page ? { ...page, annotations,
      ...(page.annotationOrder && { annotationOrder: Object.freeze(page.annotationOrder.filter(key => !removed.has(key))) }) } : candidate)
    validateAnnotationEdits(next)
    this.assert(unit, 'annotate')
    if (revision !== unit.revision || pages !== unit.pages) throw cancelPdfTask()
    this.commitPages(unit, next, 'annotate')
    return true
  }

  formFields(unit: PdfUnit, pageId?: string): readonly PdfFormField[] {
    this.assert(unit, 'view')
    const pages = new Map<number, PdfPage>()
    for (const page of unit.pages) if (page.sourceIndex !== null && (!pageId || page.id === pageId)) pages.set(page.sourceIndex, page)
    const values = pdfFormOverrides(unit.pages)
    const order = new Map(unit.pages.map((page, index) => [page.id, index]))
    const allowed = this.formFieldPermission(unit)
    const fields = unit.fields.flatMap(field => {
      const page = pages.get(field.sourceIndex)
      if (!page) return []
      const displayed = displayedPdfFormField(field, page, values.get(field.fieldId)?.value)
      return [allowed && !allowed(field.fieldId) ? Object.freeze({ ...displayed, readOnly: true }) : displayed]
    })
    return fields.sort((first, second) => order.get(first.pageId)! - order.get(second.pageId)!)
  }

  provideFormFieldPermission(unit: PdfUnit, provider: PdfFormFieldPermissionProvider): Disposable {
    if (typeof provider !== 'function') throw new TypeError('Invalid PDF form permission provider.')
    const guard = (fieldId: string, pageIds: readonly string[]) => provider(Object.freeze({
      unitId: unit.id, userId: this.commands.currentUserId, fieldId, pageIds: Object.freeze([...pageIds]),
    })) === true
    unit.formGuards.add(guard)
    this.permissionChanged(unit)
    return { dispose: () => { if (unit.formGuards.delete(guard)) this.permissionChanged(unit) } }
  }

  private formFieldPermission(unit: PdfUnit): ((fieldId: string) => boolean) | undefined {
    if (!unit.formGuards.size) return
    const { permissionRevision, revision } = unit
    const user = this.commands.currentUserId
    const guards = [...unit.formGuards]
    const assertCurrent = () => {
      if (permissionRevision !== unit.permissionRevision || revision !== unit.revision
        || user !== this.commands.currentUserId || this.units.get(unit.id) !== unit
        || guards.length !== unit.formGuards.size || guards.some(guard => !unit.formGuards.has(guard))) throw cancelPdfTask()
    }
    const pageIds = new Map(unit.pages.map(page => [page.sourceIndex, page.id]))
    const targets = new Map<string, Set<string>>()
    for (const field of [...unit.fields, ...(unit.formSubmission?.fields ?? [])]) {
      const indices = 'sourceIndex' in field ? [field.sourceIndex] : field.sourceIndices
      const ids = targets.get(field.fieldId) ?? new Set<string>()
      for (const sourceIndex of indices) {
        const pageId = pageIds.get(sourceIndex)
        if (pageId) ids.add(pageId)
      }
      targets.set(field.fieldId, ids)
    }
    const decisions = new Map<string, boolean>()
    return fieldId => {
      assertCurrent()
      const previous = decisions.get(fieldId)
      if (previous !== undefined) return previous
      const ids = [...targets.get(fieldId) ?? []]
      const allowed = guards.every(guard => {
        const accepted = guard(fieldId, ids)
        assertCurrent()
        return accepted
      })
      decisions.set(fieldId, allowed)
      return allowed
    }
  }

  private changeFormValues(unit: PdfUnit, changes: ReadonlyMap<string, PdfFormValueSpec>, nativeReset = false): boolean {
    this.assert(unit, 'fill')
    const pages = unit.pages, revision = unit.revision, user = this.commands.currentUserId
    const retained = new Set(pages.map(page => page.sourceIndex))
    const fields = nativeFormFieldsById(unit.fields, retained)
    const hidden = hiddenPdfResetFields(unit.formSubmission, pages)
    const current = pdfFormOverrides(pages)
    const accepted = new Map<string, PdfFormValueSpec>()
    const allowed = this.formFieldPermission(unit)
    for (const [id, spec] of changes) {
      if (!validPdfFieldId(id)) throw new TypeError('Invalid PDF form field identifier.')
      const widgets = fields.get(id)
      const target = nativeReset && spec.reset ? hidden.get(id) : undefined
      if (!widgets?.length && !target) throw new RangeError('PDF form field not found.')
      if (allowed && !allowed(id)) throw new Error('当前用户无权填写此 PDF 字段。')
      if (!widgets?.length) {
        if (!target || !samePdfFormValue(target.hiddenResetValue, spec.value)) throw new RangeError('Invalid hidden PDF reset.')
        if (!samePdfFormValue(current.get(id)?.value ?? target.value, target.hiddenResetValue)) {
          accepted.set(id, Object.freeze({ fieldId: id, value: target.hiddenResetValue, reset: true }))
        }
        continue
      }
      const previous = current.get(id)?.value ?? widgets[0]!.value
      const value = validatePdfFieldValue(widgets, spec.value, spec.reset, previous)
      if (!samePdfFormValue(previous, value)) accepted.set(id, Object.freeze({ fieldId: id, value, ...(spec.reset ? { reset: true } : {}) }))
    }
    if (!accepted.size) return false
    const next = applyPdfFormOverrides(pages, unit.fields, accepted, hidden)
    this.assert(unit, 'fill')
    if (unit.revision !== revision || unit.pages !== pages || this.commands.currentUserId !== user) throw cancelPdfTask()
    this.commitPages(unit, next, 'fill')
    return true
  }

  resetActionTargets(unit: PdfUnit, actionId: string, afterSubmit = false): readonly string[] {
    this.assert(unit, 'fill')
    const pages = unit.pages, revision = unit.revision, user = this.commands.currentUserId
    const targets = nativePdfResetTargets(unit.formSubmission, pages, actionId, afterSubmit)
    if (!targets?.length) return []
    const retained = new Set(pages.map(page => page.sourceIndex))
    const available = new Set(unit.fields.filter(field => !field.readOnly && retained.has(field.sourceIndex)).map(field => field.fieldId))
    const hidden = hiddenPdfResetFields(unit.formSubmission, pages)
    const allowed = this.formFieldPermission(unit)
    const selected = targets.filter(id => (available.has(id) || hidden.has(id)) && (!allowed || allowed(id)))
    if (unit.revision !== revision || unit.pages !== pages || this.commands.currentUserId !== user) throw cancelPdfTask()
    return selected.length <= 1024 ? selected : []
  }

  private resetFormValues(unit: PdfUnit, fieldIds: readonly string[] | undefined, mode: 'default' | 'empty', nativeReset = false): boolean {
    this.assert(unit, 'fill')
    if (fieldIds !== undefined && (!Array.isArray(fieldIds) || fieldIds.length > 1024 || new Set(fieldIds).size !== fieldIds.length
      || !fieldIds.every(validPdfFieldId))) throw new TypeError('Invalid PDF form field selection.')
    const fields = this.formFields(unit)
    const byId = new Map<string, PdfFormField>()
    for (const field of fields) {
      // Annotation-level locks can differ across widgets of one AcroForm field.
      if (!byId.has(field.fieldId) || !field.readOnly) byId.set(field.fieldId, field)
    }
    const hidden = nativeReset ? hiddenPdfResetFields(unit.formSubmission, unit.pages) : undefined
    if (fieldIds?.some(id => !byId.has(id) && !hidden?.has(id))) throw new RangeError('PDF form field not found.')
    const requested = new Set(fieldIds ?? byId.keys())
    const changes = new Map<string, PdfFormValueSpec>()
    for (const [id, field] of byId) {
      if (!requested.has(id) || field.readOnly) continue
      const value = pdfFieldResetValue(field, mode)
      changes.set(id, { fieldId: id, value, reset: true })
    }
    for (const [id, field] of hidden ?? []) {
      if (requested.has(id)) changes.set(id, { fieldId: id, value: field.hiddenResetValue, reset: true })
    }
    return this.changeFormValues(unit, changes, nativeReset)
  }

  contentObjects(unit: PdfUnit, pageId: string): readonly PdfContentObject[] {
    this.assert(unit, 'view')
    const page = unit.pages.find(candidate => candidate.id === pageId)
    if (!page) return []
    const source = this.nativeContentObjects(unit, page)
    const cached = this.visibleObjects.get(page)
    if (cached?.source === source) return cached.objects
    const objects = Object.freeze(visibleContentObjects(page, source))
    this.visibleObjects.set(page, { source, objects })
    return objects
  }

  private nativeContentObjects(unit: PdfUnit, page: PdfPage): readonly NativePdfContentObject[] {
    return page.sourceIndex === null ? [] : (page.textEdits && this.sourceObjectsAfterTextEdits.get(page.textEdits))
      ?? unit.contentObjects.get(page.sourceIndex) ?? []
  }

  private withSourceContentClaims(unit: PdfUnit, page: PdfPage): PdfPage {
    if (page.sourceContentObjectIds !== undefined) return page
    const sourceContentObjectIds = Object.freeze(this.nativeContentObjects(unit, page)
      .filter(object => object.id.startsWith('native-')).map(object => object.id))
    const before = pdfTextEditsBeforeObjects(page)
    return { ...page, sourceContentObjectIds, ...(before ? { textEditsBeforeObjects: before } : {}) }
  }

  private withContentObjects(unit: PdfUnit, page: PdfPage, objects: readonly PdfContentObject[]): PdfPage {
    return { ...this.withSourceContentClaims(unit, page), contentObjects: Object.freeze(objects) }
  }

  private async copyContentObjects(unit: PdfUnit, pageId: string, ids: readonly string[], options: NativePdfTaskOptions = {}): Promise<readonly PdfObjectClipboardData[] | false> {
    const revision = unit.revision, user = this.commands.currentUserId
    const check = () => {
      options.signal?.throwIfAborted()
      this.assert(unit, 'copy')
      this.assertCommandAvailable(PDF_COMMANDS.copyContentObjects, unit.id)
      this.assertCommandAvailable(PDF_COMMANDS.copyContentObject, unit.id)
      if (revision !== unit.revision || user !== this.commands.currentUserId) throw cancelPdfTask()
    }
    check()
    const page = unit.pages.find(candidate => candidate.id === pageId)
    if (!page || !Array.isArray(ids) || !ids.length || ids.length > MAX_PAGE_CONTENT_OBJECTS) return false
    const wanted = new Set(ids)
    const selected = visibleContentObjects(page, this.nativeContentObjects(unit, page)).filter(object => wanted.has(object.id))
    if (selected.length !== wanted.size) return false
    const result: PdfObjectClipboardData[] = []
    const images = new Map<string, Blob>()
    let bytes = 0
    for (const object of selected) {
      const payload = await this.snapshotContentObject(unit, page, object, options, images)
      check()
      if (object.image && payload.image && !images.has(object.image.assetId)) {
        bytes += payload.image.size
        if (bytes > MAX_PDF_IMAGE_BYTES) throw new RangeError('PDF clipboard image budget exceeded.')
        images.set(object.image.assetId, payload.image)
      }
      result.push(payload)
    }
    return Object.freeze(result)
  }

  private async copyContentObject(unit: PdfUnit, pageId: string, id: string,
    options: NativePdfTaskOptions = {}): Promise<PdfObjectClipboardData | false> {
    this.assert(unit, 'copy')
    options.signal?.throwIfAborted()
    const page = unit.pages.find(candidate => candidate.id === pageId)
    if (!page) return false
    const object = visibleContentObjects(page, this.nativeContentObjects(unit, page)).find(candidate => candidate.id === id)
    if (!object) return false
    return this.snapshotContentObject(unit, page, object, options)
  }

  async imagePreviewSource(unit: PdfUnit, pageId: string, id: string, options: NativePdfTaskOptions): Promise<Blob | undefined> {
    const revision = unit.revision, user = this.commands.currentUserId
    const check = () => {
      options.signal?.throwIfAborted()
      this.assert(unit, 'edit')
      this.assert(unit, 'copy')
      this.assertCommandAvailable(PDF_COMMANDS.copyContentObject, unit.id)
      this.assertCommandAvailable(PDF_COMMANDS.updateContentObject, unit.id)
      if (revision !== unit.revision || user !== this.commands.currentUserId) throw cancelPdfTask()
    }
    check()
    const page = unit.pages.find(candidate => candidate.id === pageId)
    if (!page) return
    const object = storedContentObjects(page, this.nativeContentObjects(unit, page)).find(item => item.id === id)
    if (!object?.image || object.locked || object.visible === false) return
    const source = await this.contentImageSource(unit, page, object, options)
    check()
    return source
  }

  private async contentImageSource(unit: PdfUnit, page: PdfPage, object: PdfContentObject, options: NativePdfTaskOptions) {
    let image = object.image ? unit.imageAssets.get(object.image.assetId)?.blob : undefined
    if (object.image && !image) {
      if (!unit.source || page.sourceIndex === null) throw new Error('The PDF clipboard image resource is missing.')
      const original = this.nativeContentObjects(unit, page).find(candidate => candidate.image?.assetId === object.image?.assetId)
      if (!original) throw new Error('The PDF clipboard image resource is missing.')
      const controller = new AbortController()
      const signal = options.signal ? AbortSignal.any([options.signal, controller.signal]) : controller.signal
      const revision = unit.revision, user = this.commands.currentUserId
      unit.tasks.add(controller)
      try {
        const result = await runNativePdf(this.nativeWorker(unit.id), unit.id, revision,
          { type: 'readObjectImage', source: unit.source, sourceIndex: page.sourceIndex, objectId: original.id,
            sourcePassword: this.credentials.get(unit) }, { ...options, signal })
        signal.throwIfAborted()
        this.assert(unit, 'copy')
        if (revision !== unit.revision || user !== this.commands.currentUserId
          || this.commands.getCommandDisabledReasons(PDF_COMMANDS.copyContentObject, unit.id).length) throw cancelPdfTask()
        image = new Blob([result.bytes], { type: `image/${result.format}` })
      } finally { unit.tasks.delete(controller) }
    }
    return image
  }

  private async snapshotContentObject(unit: PdfUnit, page: PdfPage, object: PdfContentObject, options: NativePdfTaskOptions,
    images?: ReadonlyMap<string, Blob>): Promise<PdfObjectClipboardData> {
    const image = object.image && (images?.get(object.image.assetId) ?? await this.contentImageSource(unit, page, object, options))
    const flipX = object.kind === PdfObjectKind.LINE && Math.abs(page.rotation - object.basisRotation) % 180 === 90 ? !object.flipX : object.flipX
    return normalizePdfObjectClipboard({ object: { ...object, flipX }, ...(image ? { image } : {}) })
  }

  private async pasteContentObjects(unit: PdfUnit, pageId: string, data: readonly PdfObjectClipboardData[],
    options: NativePdfTaskOptions = {}): Promise<readonly string[] | false> {
    this.assert(unit, 'edit')
    options.signal?.throwIfAborted()
    const page = unit.pages.find(candidate => candidate.id === pageId)
    if (!page) return false
    const batch = normalizePdfClipboardBatch(data)
    const objects = storedContentObjects(page, this.nativeContentObjects(unit, page))
    if (objects.length + batch.length > MAX_PAGE_CONTENT_OBJECTS) throw new RangeError('PDF page object limit exceeded.')
    const required = new Set<string>([PDF_COMMANDS.pasteContentObjects, PDF_COMMANDS.pasteContentObject])
    for (const payload of batch) required.add(payload.image ? PDF_COMMANDS.addImage : PDF_COMMANDS.addContentObject)
    if ([...required].some(id => this.commands.getCommandDisabledReasons(id, unit.id).length)) return false
    const revision = unit.revision, user = this.commands.currentUserId
    const controller = new AbortController()
    const signal = options.signal ? AbortSignal.any([controller.signal, options.signal]) : controller.signal
    const check = () => {
      signal.throwIfAborted()
      this.assert(unit, 'edit')
      for (const command of required) this.assertCommandAvailable(command, unit.id)
      if (revision !== unit.revision || user !== this.commands.currentUserId || !unit.pages.includes(page)) throw cancelPdfTask()
    }
    const assets = new Map(unit.imageAssets), ids = this.reservedElementIds(unit, page, objects)
    const resources = new Map<Blob, { assetId: string; width: number; height: number }>()
    const assetIds = new Set([...unit.contentObjects.values()].flatMap(items => items.flatMap(item => item.image ? [item.image.assetId] : [])))
    const additions: PdfContentObject[] = []
    unit.tasks.add(controller)
    try {
      check()
      for (const { object, image } of batch) {
        let input = object
        if (image) {
          let resource = resources.get(image)
          if (!resource) {
            const { format, width, height } = await this.inspectImageSource(unit, image, revision, { ...options, signal }, check)
            check()
            let assetId: string
            do { assetId = pdfRecordId('office-image') } while (assetIds.has(assetId) || assets.has(assetId))
            assets.set(assetId, Object.freeze({ id: assetId, format, blob: image }))
            resource = { assetId, width, height }
            resources.set(image, resource)
          }
          if (!object.image || resource.width !== object.image.width || resource.height !== object.image.height) {
            throw new TypeError('The PDF clipboard image does not match its resource dimensions.')
          }
          input = { ...object, image: { ...object.image, assetId: resource.assetId } }
        }
        let id: string
        do { id = pdfRecordId('office-object') } while (ids.has(id))
        ids.add(id)
        additions.push(Object.freeze({ ...normalizeContentObject(input), id, basisRotation: page.rotation }))
      }
      check()
      unit.tasks.delete(controller)
      this.commitContentObjects(unit, page, [...objects, ...additions], revision, assets, check)
      return Object.freeze(additions.map(object => object.id))
    } finally { unit.tasks.delete(controller) }
  }

  private async pasteContentObject(unit: PdfUnit, pageId: string, data: PdfObjectClipboardData,
    options?: NativePdfTaskOptions): Promise<string | false> {
    this.assert(unit, 'edit')
    options?.signal?.throwIfAborted()
    const { object, image } = normalizePdfObjectClipboard(data)
    if (!image) {
      return new FPdf(this, unit).addContentObject(pageId, object) || false
    }
    const reasons = this.commands.getCommandDisabledReasons(PDF_COMMANDS.addImage, unit.id)
    if (reasons.length) return false
    const result = await this.changeImage(unit, { pageId, file: image, bounds: object.bounds, clipboardObject: object, options })
    return typeof result === 'string' ? result : false
  }

  private commitContentObjects(unit: PdfUnit, page: PdfPage, objects: readonly PdfContentObject[], revision: number,
    imageAssets = unit.imageAssets, beforePublish?: () => void): void {
    const pages = unit.pages.map(candidate => candidate === page ? this.withContentObjects(unit, page, objects) : candidate)
    validateContentObjectEdits(pages)
    const retained = contentImageAssets(pages, imageAssets)
    this.assert(unit, 'edit')
    if (unit.revision !== revision || !unit.pages.includes(page)) throw cancelPdfTask()
    this.commitContent(unit, { ...capturePdfContent(unit), pages: adoptPages(pages), imageAssets: new Map(retained.map(asset => [asset.id, asset])) }, 'edit', beforePublish)
  }

  private takeRecordedImage(params: { pageId: string; input: PdfContentObjectInput | PdfAnnotationInput }, unit: PdfUnit) {
    const replay = this.replayImages.get(params)
    if (!replay) return undefined
    this.replayImages.delete(params)
    const { record } = replay, { input } = params
    if (unit !== replay.unit || params.pageId !== replay.pageId) throw cancelPdfTask()
    replay.check()
    if (record.kind === 'replacement') throw cancelPdfTask()
    if (record.kind === 'stamp') {
      if (input.kind !== PdfAnnotationType.STAMP || input.stampName !== PDF_CUSTOM_IMAGE_STAMP || input.stampImageAssetId !== record.asset.id) throw cancelPdfTask()
    } else if (input.kind !== PdfObjectKind.IMAGE || input.image?.assetId !== record.asset.id || input.image.visualSignature !== undefined
      || input.image.width !== record.width || input.image.height !== record.height) throw cancelPdfTask()
    return record.asset
  }

  private addContentObject(unit: PdfUnit, pageId: string, input: PdfContentObjectInput, insertion?: PdfContentObjectInsertion,
    resource?: PdfContentImageAsset): string {
    this.assert(unit, 'edit')
    const revision = unit.revision
    const page = unit.pages.find(candidate => candidate.id === pageId)
    if (!page) throw new RangeError('PDF object page not found.')
    const objects = storedContentObjects(page, this.nativeContentObjects(unit, page))
    const assets = resource ? new Map(unit.imageAssets).set(resource.id, resource) : unit.imageAssets
    if (input.kind === PdfObjectKind.IMAGE && (!input.image || !assets.has(input.image.assetId)
      && !objects.some(object => object.image?.assetId === input.image?.assetId))) {
      throw new TypeError('Use addImage to import a PDF image.')
    }
    if (insertion !== undefined && (!insertion || typeof insertion !== 'object' || Array.isArray(insertion))) throw new TypeError('Invalid PDF object insertion.')
    const { id: requestedId, index = objects.length } = insertion ?? {}
    if (!Number.isSafeInteger(index) || index < 0 || index > objects.length) throw new RangeError('Invalid PDF object index.')
    const ids = this.reservedElementIds(unit, page, objects)
    if (requestedId !== undefined && (!contentObjectId(requestedId) || ids.has(requestedId))) throw new TypeError('Invalid or duplicate PDF content object ID.')
    let id = requestedId
    if (id === undefined) {
      do { id = pdfRecordId('office-object') } while (ids.has(id))
    }
    const object: PdfContentObject = Object.freeze({ ...normalizeContentObject(input), id, basisRotation: page.rotation })
    const next = [...objects]
    next.splice(index, 0, object)
    this.commitContentObjects(unit, page, next, revision, assets)
    return id
  }

  private updateContentObject(unit: PdfUnit, pageId: string, id: string, patch: Partial<PdfContentObjectInput>,
    beforePublish?: () => void, replacement?: Extract<RecordedPdfImage, { kind: 'replacement' }>): boolean {
    this.assert(unit, 'edit')
    const revision = unit.revision
    const page = unit.pages.find(candidate => candidate.id === pageId)
    if (!page || !patch || typeof patch !== 'object') return false
    const objects = storedContentObjects(page, this.nativeContentObjects(unit, page))
    const previous = objects.find(object => object.id === id)
    if (!previous) return false
    if (patch.kind !== undefined && patch.kind !== previous.kind) throw new TypeError('PDF content object type cannot change.')
    const keys = Object.keys(patch)
    const stateOnly = keys.every(key => key === 'visible' || key === 'locked')
    if (previous.locked && !stateOnly) return false
    if (keys.some(key => (key === 'visible' || key === 'locked') && typeof patch[key] !== 'boolean')) {
      throw new TypeError('Invalid PDF object state.')
    }
    if (stateOnly && (patch.visible ?? previous.visible ?? true) === (previous.visible ?? true)
      && (patch.locked ?? previous.locked ?? false) === (previous.locked ?? false)) return false
    if (replacement) {
      if (!previous.image || previous.image.visualSignature || previous.visible === false) return false
      const { asset, width, height, imageSourceType } = replacement
      const image = { ...previous.image, assetId: asset.id, width, height, imageSourceType }
      const next = Object.freeze({ ...normalizeContentObject({ ...previous, image }), id, basisRotation: previous.basisRotation })
      const assets = new Map(unit.imageAssets).set(asset.id, asset)
      this.commitContentObjects(unit, page, objects.map(object => object === previous ? next : object), revision, assets, beforePublish)
      return true
    }
    if (patch.image !== undefined && (!previous.image || !patch.image || patch.image.assetId !== previous.image.assetId
      || patch.image.imageSourceType !== previous.image.imageSourceType
      || patch.image.width !== previous.image.width || patch.image.height !== previous.image.height)) {
      throw new TypeError('Use replaceImage to change the PDF image source.')
    }
    const currentBounds = rotateContentBounds(previous.bounds, previous.basisRotation, page.rotation)
    const body = previous.kind === PdfObjectKind.TEXT && previous.body?.kind === PdfObjectKind.PARAGRAPH && patch.body === undefined && patch.text !== undefined
      ? replacePdfTextBoxText(previous.body, patch.text) : patch.body ?? previous.body
    const normalized = normalizeContentObject({ ...previous, bounds: currentBounds, ...patch, ...(body ? { body } : {}) })
    const next: PdfContentObject = Object.freeze({ ...normalized, id, basisRotation: previous.basisRotation,
      bounds: patch.bounds !== undefined
        ? Object.freeze(rotateContentBounds(normalized.bounds, page.rotation, previous.basisRotation))
        : previous.bounds })
    if (JSON.stringify(next) === JSON.stringify(previous)) return false
    this.commitContentObjects(unit, page, objects.map(object => object === previous ? next : object), revision, unit.imageAssets, beforePublish)
    return true
  }

  private updateContentObjects(unit: PdfUnit, pageId: string, updates: readonly { id: string; patch: Partial<PdfContentObjectInput> }[]): boolean {
    this.assert(unit, 'edit')
    const revision = unit.revision
    const page = unit.pages.find(candidate => candidate.id === pageId)
    if (!page || !Array.isArray(updates) || !updates.length || updates.length > MAX_PAGE_CONTENT_OBJECTS
      || this.commands.getCommandDisabledReasons(PDF_COMMANDS.updateContentObject, unit.id).length) return false
    const objects = storedContentObjects(page, this.nativeContentObjects(unit, page))
    const byId = new Map(objects.map(object => [object.id, object]))
    const seen = new Set<string>()
    const replacements = new Map<string, PdfContentObject>()
    for (const entry of updates) {
      if (!entry || typeof entry !== 'object' || !entry.patch || typeof entry.patch !== 'object' || seen.has(entry.id)) return false
      seen.add(entry.id)
      const previous = byId.get(entry.id)
      if (!previous) return false
      const { patch } = entry
      if (patch.kind !== undefined && patch.kind !== previous.kind) throw new TypeError('PDF content object type cannot change.')
      const keys = Object.keys(patch)
      const stateOnly = keys.every(key => key === 'visible' || key === 'locked')
      if (previous.locked && !stateOnly) return false
      if (keys.some(key => (key === 'visible' || key === 'locked') && typeof patch[key] !== 'boolean')) {
        throw new TypeError('Invalid PDF object state.')
      }
      if (patch.image !== undefined && (!previous.image || !patch.image || patch.image.assetId !== previous.image.assetId
        || patch.image.imageSourceType !== previous.image.imageSourceType
        || patch.image.width !== previous.image.width || patch.image.height !== previous.image.height)) {
        throw new TypeError('Use replaceImage to change the PDF image source.')
      }
      const currentBounds = rotateContentBounds(previous.bounds, previous.basisRotation, page.rotation)
      const body = previous.kind === PdfObjectKind.TEXT && previous.body?.kind === PdfObjectKind.PARAGRAPH && patch.body === undefined && patch.text !== undefined
        ? replacePdfTextBoxText(previous.body, patch.text) : patch.body ?? previous.body
      const normalized = normalizeContentObject({ ...previous, bounds: currentBounds, ...patch, ...(body ? { body } : {}) })
      const next: PdfContentObject = Object.freeze({ ...normalized, id: previous.id, basisRotation: previous.basisRotation,
        bounds: patch.bounds !== undefined
          ? Object.freeze(rotateContentBounds(normalized.bounds, page.rotation, previous.basisRotation))
          : previous.bounds })
      if (JSON.stringify(next) !== JSON.stringify(previous)) replacements.set(previous.id, next)
    }
    if (!replacements.size) return false
    const nextObjects = objects.map(object => replacements.get(object.id) ?? object)
    this.commitContentObjects(unit, page, nextObjects, revision, unit.imageAssets, () => {
      this.assertCommandAvailable(PDF_COMMANDS.updateContentObject, unit.id)
      this.assertCommandAvailable(PDF_COMMANDS.updateContentObjects, unit.id)
    })
    return true
  }

  private removeContentObjects(unit: PdfUnit, pageId: string, ids: readonly string[]): boolean {
    this.assert(unit, 'edit')
    const revision = unit.revision
    const page = unit.pages.find(candidate => candidate.id === pageId)
    if (!page || !Array.isArray(ids) || !ids.length || ids.length > MAX_PAGE_CONTENT_OBJECTS
      || this.commands.getCommandDisabledReasons(PDF_COMMANDS.removeContentObject, unit.id).length) return false
    const wanted = new Set(ids)
    const objects = storedContentObjects(page, this.nativeContentObjects(unit, page))
    const next = objects.filter(object => !wanted.has(object.id) || object.locked)
    if (objects.length - next.length !== wanted.size) return false
    this.commitContentObjects(unit, page, next, revision, unit.imageAssets, () => {
      this.assertCommandAvailable(PDF_COMMANDS.removeContentObject, unit.id)
      this.assertCommandAvailable(PDF_COMMANDS.removeContentObjects, unit.id)
    })
    return true
  }

  private removeContentObject(unit: PdfUnit, pageId: string, id: string): boolean {
    this.assert(unit, 'edit')
    const revision = unit.revision
    const page = unit.pages.find(candidate => candidate.id === pageId)
    if (!page) return false
    const objects = storedContentObjects(page, this.nativeContentObjects(unit, page))
    const object = objects.find(object => object.id === id)
    if (!object || object.locked) return false
    this.commitContentObjects(unit, page, objects.filter(object => object.id !== id), revision)
    return true
  }

  private moveContentObject(unit: PdfUnit, pageId: string, id: string, index: number): boolean {
    this.assert(unit, 'edit')
    const revision = unit.revision
    const page = unit.pages.find(candidate => candidate.id === pageId)
    if (!page) return false
    const objects = storedContentObjects(page, this.nativeContentObjects(unit, page))
    const from = objects.findIndex(object => object.id === id)
    if (from < 0 || objects[from]!.locked || from === index) return false
    if (!Number.isSafeInteger(index) || index < 0 || index >= objects.length) throw new RangeError('Invalid PDF object layer position.')
    const next = [...objects]
    next.splice(index, 0, next.splice(from, 1)[0]!)
    this.commitContentObjects(unit, page, next, revision)
    return true
  }

  /** Record the committed operation, never a remote request or signature appearance. */
  private recordAssetCommit<T extends string | boolean>(unit: PdfUnit, step: PdfSequenceStep, asset: PdfContentImageAsset | undefined, commit: () => T): T {
    const recording = unit.recording.value
    if (!recording || this.recordingWrites.has(unit)) return commit()
    const revision = unit.revision
    let result: T | undefined
    this.recordingWrites.add(unit)
    try { return result = commit() }
    finally {
      this.recordingWrites.delete(unit)
      if (unit.recording.value === recording && unit.revision !== revision) {
        if (!result || recording.revision !== revision || unit.revision !== revision + 1 || recording.user !== this.commands.currentUserId) {
          unit.recording.value = undefined
        } else {
          try { recording.append(step, result, asset) }
          catch { unit.recording.value = undefined }
        }
      }
    }
  }

  private async inspectImageSource(unit: PdfUnit, file: Blob, revision: number, options: NativePdfTaskOptions, check: () => void) {
    const signature = new Uint8Array(await file.slice(0, 256).arrayBuffer())
    check()
    const format = detectPdfImageFormat(signature)
    if (!format) throw new TypeError('PDF image must be AVIF, BMP, GIF, JPEG, PNG or WebP.')
    const { width, height } = await runNativePdf(this.nativeWorker(unit.id),
      unit.id, revision, { type: 'inspectImage', source: file, format }, options)
    check()
    return { format, width, height }
  }

  private async changeImage(unit: PdfUnit, request: PdfImageCommand): Promise<string | boolean> {
    const stamp = !('id' in request) && request.imageStamp === true
    this.assert(unit, stamp ? 'annotate' : 'edit')
    const options = request.options ?? {}
    options.signal?.throwIfAborted()
    if (stamp) {
      this.assertCommandAvailable(PDF_COMMANDS.addAnnotation, unit.id)
      if (request.visualSignature !== undefined || request.clipboardObject !== undefined || options.imageSourceType !== undefined) throw new TypeError('Invalid image stamp source.')
      if (options.center !== undefined && (!Array.isArray(options.center) || options.center.length !== 2
        || ![options.center[0], options.center[1]].every(value => Number.isFinite(value) && value >= 0 && value <= 1)
        || 'bounds' in request && request.bounds !== undefined)) throw new RangeError('Invalid image stamp center.')
      if (options.id !== undefined || options.index !== undefined || options.crop !== undefined || options.rotation !== undefined
        || options.flipX !== undefined || options.flipY !== undefined || options.maxPageRatio !== undefined
        || [options.left, options.top, options.width, options.height].some(value => value !== undefined)) throw new TypeError('Invalid stamp placement options.')
    }
    if (!('id' in request)) pdfImageInsertionRatio(options.maxPageRatio)
    const { file, pageId } = request
    const clipboardObject = 'id' in request ? undefined : request.clipboardObject
    const imageSourceType = pdfImageSourceType(file, options.imageSourceType ?? clipboardObject?.image?.imageSourceType)
    const signatureMethod = 'id' in request ? undefined : request.visualSignature ?? clipboardObject?.image?.visualSignature
    if (!(file instanceof Blob) || !file.size || file.size > MAX_PDF_IMAGE_BYTES) throw new TypeError('Invalid PDF image source.')
    if (options.opacity !== undefined && (!Number.isFinite(options.opacity) || options.opacity < 0 || options.opacity > 1)) {
      throw new RangeError('Invalid PDF image opacity.')
    }
    const page = unit.pages.find(candidate => candidate.id === pageId)
    if (!page) throw new RangeError('PDF image page not found.')
    const objects = storedContentObjects(page, this.nativeContentObjects(unit, page))
    const previous = 'id' in request ? objects.find(object => object.id === request.id) : undefined
    if ('id' in request && (!previous?.image || previous.locked)) return false
    const placement = 'id' in request ? undefined : pdfImagePlacementBounds(page, options, request.bounds)
    const index = options.index ?? objects.length
    if (!previous && (!Number.isSafeInteger(index) || index < 0 || index > objects.length)) throw new RangeError('Invalid PDF object index.')
    if (!previous && options.id !== undefined && (!contentObjectId(options.id) || this.reservedElementIds(unit, page, objects).has(options.id))) {
      throw new TypeError('Invalid or duplicate PDF content object ID.')
    }
    const revision = unit.revision, user = this.commands.currentUserId
    const requestValues = pdfImageRequestValues(request)
    const command = 'id' in request ? PDF_COMMANDS.replaceImage : request.imageStamp ? PDF_COMMANDS.addImageStamp : request.visualSignature ? PDF_COMMANDS.addVisualSignature : PDF_COMMANDS.addImage
    const controller = new AbortController()
    const signal = options.signal ? AbortSignal.any([options.signal, controller.signal]) : controller.signal
    unit.tasks.add(controller)
    const check = () => {
      signal.throwIfAborted()
      this.assert(unit, stamp ? 'annotate' : 'edit')
      if (stamp) this.assertCommandAvailable(PDF_COMMANDS.addAnnotation, unit.id)
      this.assertCommandAvailable(command, unit.id)
      if (clipboardObject) this.assertCommandAvailable(PDF_COMMANDS.pasteContentObject, unit.id)
      if (unit.revision !== revision || this.commands.currentUserId !== user
        || pdfImageRequestValues(request).some((value, index) => !Object.is(value, requestValues[index]))) throw cancelPdfTask()
    }
    try {
      const { format, width, height } = await this.inspectImageSource(unit, file, revision, { ...options, signal }, check)
      check()
      if (clipboardObject && (clipboardObject.image?.width !== width || clipboardObject.image?.height !== height)) {
        throw new TypeError('The PDF clipboard image does not match its resource dimensions.')
      }
      if (clipboardObject && this.commands.getCommandDisabledReasons(PDF_COMMANDS.addImage, unit.id).length) return false
      let assetId: string
      const existingIds = new Set([...unit.contentObjects.values()].flatMap(objects =>
        objects.flatMap(object => object.image ? [object.image.assetId] : [])))
      do { assetId = pdfRecordId('office-image') } while (existingIds.has(assetId) || unit.imageAssets.has(assetId))
      const visualSignature = signatureMethod ?? (previous?.image?.visualSignature ? 'image' : undefined)
      const opacity = 'id' in request ? previous?.image?.opacity : options.opacity ?? clipboardObject?.image?.opacity
      const bounds = placement ?? previous?.bounds ?? pdfDefaultImageInsertionBounds(page, { width, height }, options.maxPageRatio)
      if (stamp) {
        let frame = bounds
        if (options.center) {
          const w = bounds[2] - bounds[0], h = bounds[3] - bounds[1]
          const left = Math.max(0, Math.min(1 - w, options.center[0] - w / 2))
          const top = Math.max(0, Math.min(1 - h, options.center[1] - h / 2))
          frame = [left, top, Math.min(1, left + w), Math.min(1, top + h)]
        }
        check()
        unit.tasks.delete(controller)
        const input: PdfAnnotationInput = { kind: 'stamp', stampName: PDF_CUSTOM_IMAGE_STAMP, stampImageAssetId: assetId,
          bounds: frame, opacity, author: user }
        const asset = Object.freeze({ id: assetId, format, blob: file })
        return this.recordAssetCommit(unit, { id: PDF_COMMANDS.addAnnotation, params: { pageId, input } }, asset,
          () => this.addAnnotation(unit, pageId, input, undefined, asset, check))
      }
      const [pw, ph] = page.rotation % 180 ? [page.height, page.width] : [page.width, page.height]
      const crop = previous?.image?.crop ?? clipboardObject?.image?.crop ?? (options.crop === undefined ? [0, 0, 1, 1] as const
        : pdfImageCropFractions(options.crop, options.width ?? (bounds[2] - bounds[0]) * pw, options.height ?? (bounds[3] - bounds[1]) * ph))
      const image = { assetId, width, height, crop,
        ...(imageSourceType && { imageSourceType }),
        ...(opacity === undefined ? {} : { opacity }),
        ...(visualSignature ? { visualSignature } : {}) } as const
      const assets = new Map(unit.imageAssets)
      assets.set(assetId, Object.freeze({ id: assetId, format, blob: file }))
      unit.tasks.delete(controller)
      if (previous) {
        const object = Object.freeze({ ...normalizeContentObject({ ...previous, image }), id: previous.id, basisRotation: previous.basisRotation })
        const commit = () => {
          this.commitContentObjects(unit, page, objects.map(candidate => candidate === previous ? object : candidate), revision, assets, check)
          return true
        }
        if (visualSignature) return commit()
        return this.recordAssetCommit(unit, { id: PDF_COMMANDS.updateContentObject,
          params: { pageId, id: previous.id, replacementAssetId: assetId, patch: { image } } }, assets.get(assetId)!, commit)
      }
      if ('id' in request) return false
      let id = options.id
      if (id === undefined) {
        const used = this.reservedElementIds(unit, page, objects)
        do { id = pdfRecordId('office-object') } while (used.has(id))
      }
      const object = Object.freeze({ ...normalizeContentObject({ ...clipboardObject, kind: 'image', bounds, image,
        angle: options.rotation ?? clipboardObject?.angle, flipX: options.flipX ?? clipboardObject?.flipX,
        flipY: options.flipY ?? clipboardObject?.flipY }), id, basisRotation: page.rotation })
      const next = [...objects]
      next.splice(index, 0, object)
      const commit = () => {
        this.commitContentObjects(unit, page, next, revision, assets, check)
        return object.id
      }
      if (visualSignature || clipboardObject || !unit.recording.value) return commit()
      const { basisRotation: _basis, id: _id, ...input } = object
      return this.recordAssetCommit(unit, { id: PDF_COMMANDS.addContentObject,
        params: { pageId, input, insertion: options.index === undefined ? undefined : { index } } }, assets.get(assetId)!, commit)
    } finally { unit.tasks.delete(controller) }
  }

  private notify(unit: PdfUnit): void {
    for (const listener of [...unit.listeners]) {
      if (!unit.listeners.has(listener)) continue
      try { listener() } catch (error) { this.commands.reportObserverError('CommandExecuted', error) }
    }
  }

  async paintBoundsThroughCommand(unit: PdfUnit, pageId: string, options: NativePdfTaskOptions): Promise<PdfPaintedBounds | null> {
    const view = this.captureView(unit.id)
    this.assert(unit, 'view')
    const params = Object.freeze({ unitId: unit.id, pageId, options: Object.freeze({ ...options }) })
    this.asyncTargets.set(params, { unit, revision: unit.revision, userId: this.commands.currentUserId, assertCurrent: view.assertCurrent })
    try {
      const result = await this.commands.executeCommand<typeof params, PdfPaintedBounds | null | false>(PDF_COMMANDS.paintedBounds, params)
      if (result === false) throw cancelPdfTask()
      params.options.signal?.throwIfAborted()
      view.assertCurrent()
      this.assertCommandAvailable(PDF_COMMANDS.paintedBounds, unit.id)
      return result
    } finally { this.asyncTargets.delete(params) }
  }

  private async measurePagePaint(unit: PdfUnit, pageId: string, options: NativePdfTaskOptions): Promise<PdfPaintedBounds | null> {
    this.assert(unit, 'view')
    this.assertCommandAvailable(PDF_COMMANDS.paintedBounds, unit.id)
    const revision = unit.revision, user = this.commands.currentUserId
    const page = unit.pages.find(item => item.id === pageId)
    if (!page) throw new RangeError('PDF page not found.')
    const controller = new AbortController()
    const signal = options.signal ? AbortSignal.any([options.signal, controller.signal]) : controller.signal
    unit.tasks.add(controller)
    try {
      const plan = { ...textPagePlan(page), ...annotationPlan(page, this.nativeAnnotations(unit, page)) }
      const source = page.sourceIndex !== null || page.blankFrameSourceIndex !== undefined && page.contentObjects?.length ? unit.source : null
      if (!source) delete plan.blankFrameSourceIndex
      const nativePaintEdges = page.sourceIndex !== null && !page.textEdits?.length && page.contentObjects === undefined
        ? unit.information?.nativePaintEdges?.[page.sourceIndex] : undefined
      const result = await runNativePdf(this.renderWorker(unit.id, false), unit.id, revision, {
        type: 'render', source, sourcePassword: source ? this.credentials.get(unit) : undefined,
        input: { page: plan, dpi: 144, includeAnnotations: false, boundsOnly: true, ...(nativePaintEdges && { nativePaintEdges }) }, images: contentImageAssets([page], unit.imageAssets),
      }, { ...options, signal })
      signal.throwIfAborted()
      this.assert(unit, 'view')
      this.assertCommandAvailable(PDF_COMMANDS.paintedBounds, unit.id)
      if (revision !== unit.revision || this.commands.currentUserId !== user) throw cancelPdfTask()
      return result
    } finally { unit.tasks.delete(controller) }
  }

  async renderPage(unit: PdfUnit, pageId: string, options: PdfRenderOptions): Promise<PdfRenderedPage> {
    this.assert(unit, 'view')
    if (options.thumbnail !== undefined && typeof options.thumbnail !== 'boolean') throw new TypeError('Invalid PDF thumbnail flag.')
    const preview = options.contentObjectPreview, editing = options.editingContentObjectId ?? options.editingTextBoxId
    const annotation = options.annotationPreview, link = options.linkPreview
    const previews = [annotation, link, preview, options.editingContentObjectId, options.editingTextBoxId].filter(value => value !== undefined)
    if (options.dragBackdrop && !annotation && !link && !preview) throw new TypeError('PDF drag backing requires a transform.')
    if (previews.length > 1) {
      throw new TypeError('Conflicting PDF edit previews.')
    }
    if (editing !== undefined && !contentObjectId(editing)) throw new TypeError('Invalid PDF editing object ID.')
    if ((options.editingContentObjectBody !== undefined || options.editingContentObjectBounds !== undefined) && options.editingContentObjectId === undefined) {
      throw new TypeError('PDF draft backing requires an editing content object ID.')
    }
    const verifyPreview = () => {
      if (annotation !== undefined) {
        this.assert(unit, 'annotate')
        if (this.commands.getCommandDisabledReasons(PDF_COMMANDS.updateAnnotation, unit.id).length) {
          throw new Error('PDF annotation updates are locked.')
        }
        return
      }
      this.assert(unit, 'edit')
      if (link !== undefined) {
        if (this.commands.getCommandDisabledReasons(PDF_COMMANDS.updateLink, unit.id).length) throw new Error('PDF link updates are locked.')
        return
      }
      if (this.commands.getCommandDisabledReasons(PDF_COMMANDS.updateContentObject, unit.id).length) {
        throw new Error('PDF content object updates are locked.')
      }
    }
    if (previews.length) verifyPreview()
    const page = unit.pages.find(candidate => candidate.id === pageId)
    if (!page) throw new RangeError('PDF page not found.')
    const dpi = options.dpi ?? 96
    if (!Number.isSafeInteger(dpi) || dpi < 1 || dpi > 600) throw new RangeError('Invalid PDF resolution.')
    const includeAnnotations = options.includeAnnotations ?? true
    if (typeof includeAnnotations !== 'boolean') throw new TypeError('Invalid PDF annotation display setting.')
    const revision = unit.revision, userId = this.commands.currentUserId
    let renderPage = page
    if (link !== undefined) {
      if (!link || !includeAnnotations || !this.links(unit, pageId).some(item => item.id === link.linkId)) {
        throw new TypeError('The PDF link must be visible to preview its appearance.')
      }
    } else if (annotation !== undefined) {
      if (!includeAnnotations) throw new TypeError('Annotation preview requires visible annotations.')
      renderPage = previewAnnotationTransform(page, this.nativeAnnotations(unit, page), annotation, options.dragBackdrop)
      validateAnnotationEdits(unit.pages.map(candidate => candidate === page ? renderPage : candidate))
      if (revision !== unit.revision || userId !== this.commands.currentUserId) throw cancelPdfTask()
    } else if (preview !== undefined || editing !== undefined) {
      const objects = storedContentObjects(page, this.nativeContentObjects(unit, page))
      if (preview !== undefined) {
        const transformed = previewContentObjectTransform(page, objects, preview)
        renderPage = this.withContentObjects(unit, page, options.dragBackdrop
          ? objects.map(object => object.id === preview.objectId ? { ...object, visible: false } : object) : transformed)
      } else {
        const box = objects.find(object => object.id === editing && !object.wordArt
          && (options.editingContentObjectId === undefined ? object.kind === PdfObjectKind.TEXT : object.kind === PdfObjectKind.TEXT || !!object.body))
        if (!box) throw new RangeError('PDF editing text object not found.')
        // Keep stacking, fill and stroke; story and auto-fit frame share one temporary page.
        const body = options.editingContentObjectBody === undefined ? box.body : normalizePdfStructuredContent(options.editingContentObjectBody)
        const bounds = options.editingContentObjectBounds === undefined ? box.bounds
          : rotateContentBounds(options.editingContentObjectBounds, page.rotation, box.basisRotation)
        const candidate = body === box.body && bounds === box.bounds ? box : { ...box, ...normalizeContentObject({ ...box, bounds, body }) }
        renderPage = this.withContentObjects(unit, page, objects.map(object => object === box ? pdfContentTextBackdrop(candidate) : object))
      }
    }
    const controller = new AbortController()
    unit.tasks.add(controller)
    const signal = options.signal ? AbortSignal.any([options.signal, controller.signal]) : controller.signal
    try {
      const { sourceIndex } = page
      const retainFrame = page.blankFrameSourceIndex !== undefined
        && (!!renderPage.contentObjects?.length || includeAnnotations && !!renderPage.annotations?.length)
      const usesSource = sourceIndex !== null || retainFrame
      const plan = { ...textPagePlan(renderPage),
        ...(includeAnnotations && pdfLinkAppearancePlan(renderPage, sourceIndex === null ? [] : unit.links.get(sourceIndex) ?? [], link, options.dragBackdrop)),
        ...(page.formValues?.length ? { formValues: page.formValues } : {}),
        ...annotationPlan(renderPage, this.nativeAnnotations(unit, page)) }
      if (!usesSource) delete plan.blankFrameSourceIndex
      const image = await runNativePdf(this.renderWorker(unit.id, options.thumbnail === true), unit.id, revision,
        { type: 'render', source: usesSource ? unit.source : null, sourcePassword: usesSource ? this.credentials.get(unit) : undefined,
          input: { page: plan, dpi, includeAnnotations }, images: contentImageAssets([renderPage], unit.imageAssets) }, { ...options, signal })
      signal.throwIfAborted()
      this.assert(unit, 'view')
      if (previews.length) verifyPreview()
      if (unit.revision !== revision || this.commands.currentUserId !== userId) throw cancelPdfTask()
      return image
    } finally { unit.tasks.delete(controller) }
  }

  assert(unit: PdfUnit, action: PdfCapability): void {
    const studio = this.commands
    if (studio.isDisposed || this.units.get(unit.id) !== unit) throw cancelPdfTask()
    const userId = studio.currentUserId
    const revision = unit.revision
    const providers = [...unit.permissions]
    studio.assertContentReadAllowed(unit.id)
    const editing = action === 'edit' || action === 'assemble' || action === 'annotate' || action === 'fill'
    if (editing && !studio.pdfEditorEnabled) throw new Error('PDF editing is disabled for this studio.')
    const filePermissions = unit.information?.permissions
    if (filePermissions && (
      (action === 'copy' || action === 'export') && !filePermissions.copy
      || action === 'print' && !filePermissions.print
      || action === 'edit' && !filePermissions.modify
      || (action === 'assemble' || action === 'annotate' || action === 'fill') && !filePermissions[action]
    )) throw new Error('PDF file permissions deny this operation.')
    if (editing && unit.information?.signed) throw new Error('Editing this PDF would invalidate a digital signature.')
    const shared: PdfSharedCapability = editing ? 'edit' : action === 'save' ? 'export' : action
    if (shared === 'export' || shared === 'print') studio.assertRegisteredOutputPermission(unit.id, shared)
    if (action === 'copy') studio.assertCanCopyContent(unit.id)
    const view = { unitId: unit.id, userId, action: 'view' } as const
    const target = { unitId: unit.id, userId, action: shared, operation: action } as const
    if (providers.some(provider => provider(view) !== true || (action !== 'view' && provider(target) !== true))) {
      throw new Error('PDF permission denied.')
    }
    if (studio.isDisposed || this.units.get(unit.id) !== unit || studio.currentUserId !== userId || unit.revision !== revision
      || providers.length !== unit.permissions.size || providers.some(provider => !unit.permissions.has(provider))) {
      throw cancelPdfTask()
    }
  }

  dispose(): void {
    for (const id of Array.from(this.opening.keys())) this.close(id)
    for (const id of Array.from(this.units.keys())) this.close(id)
    for (const registration of this.subscriptions) registration.dispose()
    this.workbench.dispose()
  }

  private requireUnit(id: string): PdfUnit {
    const unit = this.units.get(id)
    if (!unit) throw new Error('PDF unit not found.')
    return unit
  }

  private availableId(value?: string): string {
    if (this.commands.isDisposed) throw cancelPdfTask()
    const id = idValue(value ?? `pdf-${Date.now()}-${++nextUnit}`)
    if (this.units.has(id) || this.opening.has(id) || this.commands.getWorkbookModel(id) || this.commands.getDocumentModel(id)) {
      throw new Error('Office unit ID already in use.')
    }
    return id
  }

  private validateBlank({ width, height }: Pick<PdfPage, 'width' | 'height'>): void {
    if (![width, height].every(value => Number.isFinite(value) && value > 0)) {
      throw new RangeError('Invalid PDF paper size.')
    }
  }

  private adopt(id: string, name: string, source: Blob | null, pages: readonly PdfPage[], makeCurrent = true,
    paperSize: Readonly<Pick<PdfPage, 'width' | 'height'>> = pages[0]!,
    inspection?: Omit<PdfInspection, 'pages'>,
    assets?: ReadonlyMap<string, PdfContentImageAsset>,
    password?: string,
  ): FPdf {
    this.availableId(id)
    this.validateBlank(paperSize)
    const unit: PdfUnit = { id, name, ...inspectedState(source, pages, inspection, assets), revision: 0,
      before: [], after: [], tasks: new Set(), permissions: new Set(), permissionRevision: 0, listeners: new Set(), recording: shallowRef<PdfCommandRecording>(), closeListeners: new Set(), writeGuards: new Set(), formGuards: new Set(),
      paperSize: Object.freeze({ width: paperSize.width, height: paperSize.height }) }
    if (inspection?.information.permissions) this.credentials.set(unit, pdfPassword(password ?? ''))
    this.units.set(id, unit)
    if (makeCurrent) this.active.value = id
    return new FPdf(this, unit)
  }

  private async inspect(unitId: string, source: Blob, options: PdfOpenOptions, controller = new AbortController()) {
    const password = options.password === undefined ? undefined : pdfPassword(options.password)
    const userId = this.commands.currentUserId
    this.opening.set(unitId, controller)
    try {
      this.commands.assertContentReadAllowed(unitId)
      const signal = options.signal ? AbortSignal.any([options.signal, controller.signal]) : controller.signal
      const { pages, information, outline, links, annotations, fields, formSubmission, contentObjects } = await runNativePdf(this.nativeWorker(unitId), unitId, 0,
        { type: 'inspect', source, sourcePassword: password }, { ...options, signal })
      signal.throwIfAborted()
      this.commands.assertContentReadAllowed(unitId)
      if (this.commands.currentUserId !== userId || this.opening.get(unitId) !== controller) throw cancelPdfTask()
      return { pages: pages.map((page, index) => ({ ...page, id: `page-${index + 1}`, sourceIndex: index })),
        information, outline, links, annotations, fields, formSubmission, contentObjects }
    } finally {
      password?.fill(0)
      if (this.opening.get(unitId) === controller) this.opening.delete(unitId)
    }
  }

  private change(id: string, change: PdfPageChange): boolean {
    const unit = this.requireUnit(id)
    this.assert(unit, 'assemble')
    const revision = unit.revision
    const sourcePages = unit.pages
    // Univer PDF insertPage inherits the neighboring frame when size is unspecified.
    const requested = change.type === 'insert' && (change.width !== undefined || change.height !== undefined)
      ? { ...change, width: change.width ?? unit.paperSize.width, height: change.height ?? unit.paperSize.height }
      : change
    const next = changePdfPages(sourcePages, requested)
    if (next === unit.pages) return false
    if (change.type === 'insert') this.validateBlank(next[change.index]!)
    if (next.length < sourcePages.length && unit.formSubmission?.fields.some(field => field.hiddenResetButtonPages)) {
      const retained = hiddenPdfResetFields(unit.formSubmission, next)
      const overrides = pdfFormOverrides(next)
      for (const field of unit.formSubmission.fields) {
        if (field.hiddenResetButtonPages && overrides.has(field.fieldId) && !retained.has(field.fieldId)) {
          throw new RangeError('请先撤销表单重置，或同时移除该隐藏按钮组的所有页面。')
        }
      }
    }
    this.assert(unit, 'assemble')
    if (unit.revision !== revision || unit.pages !== sourcePages) throw cancelPdfTask()
    this.commitPages(unit, next, 'assemble')
    return true
  }

  private commitPages(unit: PdfUnit, next: readonly PdfPage[], action: PdfMutationCapability = 'edit',
    beforePublish?: () => void, requiresAnnotation = false): void {
    const assets = contentImageAssets(next, unit.imageAssets)
    this.commitContent(unit, { ...capturePdfContent(unit), pages: adoptPages(next),
      imageAssets: assets.length === unit.imageAssets.size ? unit.imageAssets : new Map(assets.map(asset => [asset.id, asset])) }, action, beforePublish, requiresAnnotation)
  }

  private changePageNumbers(unit: PdfUnit, change: PdfPageNumberChange): boolean {
    this.assert(unit, 'edit')
    const revision = unit.revision
    const candidate = changePdfPageNumbers(unit.pages, change, unit.contentObjects)
    if (candidate === unit.pages) return false
    this.assert(unit, 'edit')
    if (revision !== unit.revision) throw cancelPdfTask()
    this.commitPages(unit, candidate)
    return true
  }

  private commitContent(unit: PdfUnit, content: PdfContentState, action: PdfMutationCapability = 'edit',
    beforePublish?: () => void, requiresAnnotation = false): void {
    if (unit.source === content.source && unit.pages.some(page => page.elementStack)) {
      const prior = new Map(unit.pages.map(page => [page.id, page]))
      const pages = content.pages.map(page => {
        const old = prior.get(page.id)
        if (!old?.elementStack || old === page || old.elementStack !== page.elementStack) return page
        const source = this.nativeContentObjects(unit, page), native = this.nativeAnnotations(unit, page)
        const previous = pdfElementSlots(old.elementStack, storedContentObjects(old, source), visibleAnnotations(old, native))
        const stack = projectPdfElementStack(previous, storedContentObjects(page, source), visibleAnnotations(page, native))
        if (stack === page.elementStack) return page
        const { elementStack: _previous, ...rest } = page
        return stack ? { ...rest, elementStack: stack } : rest
      })
      content = { ...content, pages: adoptPages(pages) }
    }
    this.assertWriteGuards(unit, content, action)
    beforePublish?.()
    this.stepGuards.get(unit)?.()
    unit.before.push({ state: capturePdfContent(unit), action, requiresAnnotation })
    const sources = new Set<Blob>()
    let bytes = 0
    if (content.source) {
      sources.add(content.source)
      bytes = content.source.size
    }
    for (const { blob } of content.imageAssets.values()) if (!sources.has(blob)) { sources.add(blob); bytes += blob.size }
    let prune = Math.max(0, unit.before.length - MAX_HISTORY)
    for (let index = unit.before.length - 1; index >= prune; index--) {
      const { state } = unit.before[index]!
      const files = [...state.imageAssets.values()].map(asset => asset.blob)
      if (state.source) files.push(state.source)
      for (const file of files) if (!sources.has(file)) { sources.add(file); bytes += file.size }
      if (bytes > MAX_SOURCE_HISTORY_BYTES) {
        prune = index + 1
        break
      }
    }
    if (prune) unit.before.splice(0, prune)
    unit.after.length = 0
    this.publish(unit, content)
  }

  private assertCommandAvailable(command: string, unitId: string): void {
    const reasons = this.commands.getCommandDisabledReasons(command, unitId)
    if (reasons.length) throw new OfficeCommandDisabledError(command, reasons)
  }

  private assertWriteGuards(unit: PdfUnit, content: PdfContentState, action: PdfMutationCapability): void {
    const revision = unit.revision, user = this.commands.currentUserId
    const fieldGuards = [...unit.formGuards]
    const guards = [...unit.writeGuards], permissions = [...unit.permissions]
    const prior = unit.source === content.source ? new Map(unit.pages.map(page => [page.id, page])) : undefined
    const interleaved = prior && content.pages.some(page => {
      const old = prior.get(page.id)
      if (!old || old.elementStack === page.elementStack) return false
      if (old.sourceIndex !== page.sourceIndex) return true
      const objects = this.nativeContentObjects(unit, page), annotations = this.nativeAnnotations(unit, page)
      const layers = (state: PdfPage) => ({ elementStack: state.elementStack,
        content: storedContentObjects(state, objects), annotation: visibleAnnotations(state, annotations) })
      const owner = pdfStackProjectionOwner(layers(old), layers(page))
      return !(owner === 'content' && action === 'edit' || owner === 'annotation' && action === 'annotate')
    })
    if (guards.length) {
      const previous = snapshotOfPdfUnit(unit), next = snapshotOfPdfUnit(unit, content)
      for (const guard of guards) guard(previous, next)
      this.assert(unit, action)
    }
    if (fieldGuards.length && action === 'fill') {
      const before = pdfFormOverrides(unit.pages), after = pdfFormOverrides(content.pages)
      const allowed = this.formFieldPermission(unit)
      for (const id of new Set([...before.keys(), ...after.keys()])) {
        const a = before.get(id), b = after.get(id)
        if (a && b && !!a.reset === !!b.reset && samePdfFormValue(a.value, b.value)) continue
        if (!allowed?.(id)) throw new Error('当前用户无权填写此 PDF 字段。')
      }
    }
    if (interleaved) {
      this.assert(unit, 'edit')
      this.assert(unit, 'annotate')
    }
    if (unit.revision !== revision || this.commands.currentUserId !== user
      || guards.length !== unit.writeGuards.size || guards.some(guard => !unit.writeGuards.has(guard))
      || fieldGuards.length !== unit.formGuards.size || fieldGuards.some(guard => !unit.formGuards.has(guard))
      || permissions.length !== unit.permissions.size || permissions.some(provider => !unit.permissions.has(provider))) throw cancelPdfTask()
  }

  private travel(id: string, direction: 'undo' | 'redo'): boolean {
    const unit = this.requireUnit(id)
    const [from, to] = direction === 'undo' ? [unit.before, unit.after] : [unit.after, unit.before]
    const next = from.at(-1)
    if (!next) return false
    const revision = unit.revision, user = this.commands.currentUserId
    this.assert(unit, next.action)
    if (next.requiresAnnotation) this.assert(unit, 'annotate')
    this.assertWriteGuards(unit, next.state, next.action)
    if (next.requiresAnnotation) {
      this.assert(unit, next.action)
      this.assert(unit, 'annotate')
    }
    // Permission providers and synchronization guards can acquire a scoped lock.
    this.assertCommandAvailable(PDF_COMMANDS[direction], id)
    if (this.units.get(id) !== unit || unit.revision !== revision || user !== this.commands.currentUserId || from.at(-1) !== next) throw cancelPdfTask()
    from.pop()
    to.push({ ...next, state: capturePdfContent(unit) })
    this.publish(unit, next.state)
    return true
  }

  private cancelTasks(unit: PdfUnit): void {
    const tasks = [...unit.tasks]
    unit.tasks.clear()
    for (const task of tasks) task.abort(cancelPdfTask())
  }

  private publish(unit: PdfUnit, content: PdfContentState): void {
    Object.assign(unit, content)
    unit.revision++
    if (!this.recordingWrites.has(unit)) unit.recording.value = undefined
    this.cancelTasks(unit)
    this.notify(unit)
  }

  private async exportUnit(unit: PdfUnit, options: PdfExportOptions): Promise<File> {
    const action = pdfOutputCapability(options)
    this.assert(unit, action)
    this.assertCommandAvailable(PDF_COMMANDS.export, unit.id)
    const revision = unit.revision, userId = this.commands.currentUserId
    const base = unit.pages, ids = options.pageIds
    const pages = ids === undefined ? base : pdfSelectedPageIndices(base, ids).map(index => base[index]!)
    const requestedName = nameValue(options.fileName ?? unit.name).replace(/[\\/:*?"<>|]/g, '_')
    const fileName = /\.pdf$/i.test(requestedName) ? requestedName : `${requestedName}.pdf`
    const controller = new AbortController()
    unit.tasks.add(controller)
    const signal = options.signal ? AbortSignal.any([options.signal, controller.signal]) : controller.signal
    try {
      const bytes = await runNativePdf(this.nativeWorker(unit.id), unit.id, revision,
        { type: 'write', source: unit.source, sourcePassword: this.credentials.get(unit), plan: pagePlan(pages, unit.links, unit.annotations), extraction: ids !== undefined,
          images: contentImageAssets(pages, unit.imageAssets) }, { ...options, signal })
      signal.throwIfAborted()
      this.assertCommandAvailable(PDF_COMMANDS.export, unit.id)
      this.assert(unit, action)
      if (unit.revision !== revision || this.commands.currentUserId !== userId) throw cancelPdfTask()
      return new File([bytes], fileName, { type: 'application/pdf' })
    } finally { unit.tasks.delete(controller) }
  }

  private async appendUnit(unit: PdfUnit, files: File | readonly File[], options: PdfAppendOptions): Promise<PdfAppendOutcome> {
    this.assert(unit, 'assemble')
    options.signal?.throwIfAborted()
    const additions = Array.isArray(files) ? [...files] : [files as File]
    if (!additions.length || additions.length > 32 || additions.some(file => !(file instanceof File) || !file.size)) {
      throw new TypeError('Invalid PDFs to insert.')
    }
    const base = capturePdfContent(unit)
    const index = options.index ?? base.pages.length
    if (!Number.isSafeInteger(index) || index < 0 || index > base.pages.length) throw new RangeError('Invalid PDF page insertion position.')
    const revision = unit.revision, userId = this.commands.currentUserId
    const controller = new AbortController()
    unit.tasks.add(controller)
    const signal = options.signal ? AbortSignal.any([options.signal, controller.signal]) : controller.signal
    const worker = this.nativeWorker(unit.id)
    const check = () => {
      signal.throwIfAborted()
      this.assert(unit, 'assemble')
      this.assertCommandAvailable(PDF_COMMANDS.appendPages, unit.id)
      if (unit.revision !== revision || unit.pages !== base.pages || this.commands.currentUserId !== userId) throw cancelPdfTask()
    }
    try {
      const { bytes, warnings } = await runNativePdf(worker, unit.id, revision, {
        type: 'merge', source: base.source, sourcePassword: this.credentials.get(unit), plan: pagePlan(base.pages, base.links, base.annotations), additions, index,
        images: contentImageAssets(base.pages, base.imageAssets),
      }, { ...options, signal })
      check()
      const source = new Blob([bytes], { type: 'application/pdf' })
      const inspection = await runNativePdf(worker, unit.id, revision, { type: 'inspect', source, sourcePassword: this.credentials.get(unit) }, { ...options, signal })
      check()
      const inserted = inspection.pages.length - base.pages.length
      if (inserted < 1 || inspection.information.signed) throw new Error('Invalid merged PDF page tree.')
      const used = new Set(base.pages.map(page => page.id))
      const pageIds: string[] = []
      const pages = inspection.pages.map((geometry, sourceIndex): PdfPage => {
        if (sourceIndex < index || sourceIndex >= index + inserted) {
          const prior = base.pages[sourceIndex < index ? sourceIndex : sourceIndex - inserted]!
          return { ...geometry, sourceIndex, id: prior.id }
        }
        let id: string
        do { id = pdfRecordId('pdf-page') } while (used.has(id))
        used.add(id)
        pageIds.push(id)
        return { ...geometry, sourceIndex, id }
      })
      unit.tasks.delete(controller)
      this.commitContent(unit, inspectedState(source, pages, inspection), 'assemble', check)
      return { pageIds: Object.freeze(pageIds), warnings: Object.freeze([...warnings]) }
    } finally { unit.tasks.delete(controller) }
  }

  private async copyPage(unit: PdfUnit, pageId: string, options: NativePdfTaskOptions,
    assertRequest: () => void): Promise<PdfCopyPageOutcome> {
    this.assert(unit, 'assemble')
    this.assert(unit, 'copy')
    assertRequest()
    const base = capturePdfContent(unit), index = base.pages.findIndex(page => page.id === pageId)
    if (index < 0) throw new RangeError('PDF page to copy was not found.')
    if (base.pages.length >= 4000) throw new RangeError('PDF page limit reached.')
    const revision = unit.revision, userId = this.commands.currentUserId
    const controller = new AbortController()
    unit.tasks.add(controller)
    const signal = options.signal ? AbortSignal.any([options.signal, controller.signal]) : controller.signal
    const check = () => {
      signal.throwIfAborted()
      assertRequest()
      this.assert(unit, 'assemble')
      this.assert(unit, 'copy')
      this.assertCommandAvailable(PDF_COMMANDS.copyPage, unit.id)
      if (unit.revision !== revision || unit.pages !== base.pages || this.commands.currentUserId !== userId) throw cancelPdfTask()
    }
    const worker = this.nativeWorker(unit.id)
    try {
      check()
      const { bytes, warnings } = await runNativePdf(worker, unit.id, revision, {
        type: 'copyPage', source: base.source, sourcePassword: this.credentials.get(unit),
        plan: pagePlan(base.pages, base.links, base.annotations), index, images: contentImageAssets(base.pages, base.imageAssets),
      }, { ...options, signal })
      check()
      const source = new Blob([bytes], { type: 'application/pdf' })
      const inspection = await runNativePdf(worker, unit.id, revision,
        { type: 'inspect', source, sourcePassword: this.credentials.get(unit) }, { ...options, signal })
      check()
      if (inspection.pages.length !== base.pages.length + 1 || inspection.information.signed) throw new Error('Invalid copied PDF page tree.')
      const used = new Set(base.pages.map(page => page.id))
      let copyId: string
      do { copyId = pdfRecordId('pdf-page') } while (used.has(copyId))
      const insertion = index + 1
      const pages = inspection.pages.map((geometry, sourceIndex): PdfPage => ({ ...geometry, sourceIndex,
        id: sourceIndex === insertion ? copyId : base.pages[sourceIndex < insertion ? sourceIndex : sourceIndex - 1]!.id }))
      unit.tasks.delete(controller)
      this.commitContent(unit, inspectedState(source, pages, inspection), 'assemble', check)
      return Object.freeze({ pageId: copyId, warnings: Object.freeze([...warnings]) })
    } finally { unit.tasks.delete(controller) }
  }

  private async sanitizeUnit(unit: PdfUnit, options: PdfSanitizeOptions): Promise<File> {
    this.assert(unit, 'export')
    options.signal?.throwIfAborted()
    const { metadata = false, annotations = false, attachments = false, forms = false, croppedContent = false, croppedImagePixels = false, nativeCroppedImagePixels = false, hiddenLayers = false } = options
    if (![metadata, annotations, attachments, forms, croppedContent, croppedImagePixels, nativeCroppedImagePixels, hiddenLayers].every(value => typeof value === 'boolean')) {
      throw new TypeError('Invalid PDF cleanup options.')
    }
    const base = capturePdfContent(unit)
    const fileName = nameValue(options.fileName ?? `${unit.name.replace(/\.pdf$/i, '')}-clean.pdf`).replace(/[\\/:*?"<>|]/g, '_')
    this.assertCommandAvailable(PDF_COMMANDS.sanitize, unit.id)
    const revision = unit.revision, userId = this.commands.currentUserId
    const controller = new AbortController()
    unit.tasks.add(controller)
    const signal = options.signal ? AbortSignal.any([options.signal, controller.signal]) : controller.signal
    try {
      const bytes = await runNativePdf(this.nativeWorker(unit.id), unit.id, revision, {
        type: 'sanitize', source: base.source, sourcePassword: this.credentials.get(unit), plan: pagePlan(base.pages, base.links, base.annotations),
        images: contentImageAssets(base.pages, base.imageAssets), flags: { metadata, annotations, attachments, forms, ...(croppedContent && { croppedContent }), ...(croppedImagePixels && { croppedImagePixels }), ...(nativeCroppedImagePixels && { nativeCroppedImagePixels }), ...(hiddenLayers && { hiddenLayers }) },
      }, { ...options, signal })
      signal.throwIfAborted()
      this.assertCommandAvailable(PDF_COMMANDS.sanitize, unit.id)
      this.assert(unit, 'export')
      if (unit.revision !== revision || this.commands.currentUserId !== userId) throw cancelPdfTask()
      return new File([bytes], /\.pdf$/i.test(fileName) ? fileName : `${fileName}.pdf`, { type: 'application/pdf' })
    } finally { unit.tasks.delete(controller) }
  }

  private async downloadAs(unit: PdfUnit, format: PdfDownloadFormat, options: PdfDownloadOptions, assertOwner?: () => void): Promise<File> {
    this.assert(unit, 'export')
    if (pdfDownloadRequiresCopy(format)) this.assert(unit, 'copy')
    options.signal?.throwIfAborted()
    const base = capturePdfContent(unit)
    const output = nativePdfDownload(format, base.pages, options)
    const { suffix, mimeType } = pdfDownloadFileType(format, output.pages.length)
    const fallback = unit.name.replace(/\.pdf$/i, '') + (format === 'pdfa' ? '-pdfa' : '')
    const requested = nameValue(options.fileName ?? fallback).replace(/[\\/:*?"<>|]/g, '_')
    const name = requested.toLowerCase().endsWith(`.${suffix}`) ? requested : `${requested}.${suffix}`
    this.assertCommandAvailable(PDF_COMMANDS.downloadAs, unit.id)
    const revision = unit.revision, userId = this.commands.currentUserId
    const controller = new AbortController()
    unit.tasks.add(controller)
    const signal = options.signal ? AbortSignal.any([options.signal, controller.signal]) : controller.signal
    const check = () => {
      signal.throwIfAborted()
      assertOwner?.()
      this.assertCommandAvailable(PDF_COMMANDS.downloadAs, unit.id)
      this.assert(unit, 'export')
      if (pdfDownloadRequiresCopy(format)) this.assert(unit, 'copy')
      if (unit.revision !== revision || this.commands.currentUserId !== userId) throw cancelPdfTask()
    }
    try {
      const bytes = await runNativePdf(this.nativeWorker(unit.id), unit.id, revision, {
        type: 'download', source: base.source, sourcePassword: this.credentials.get(unit), plan: pagePlan(base.pages, base.links, base.annotations),
        images: contentImageAssets(base.pages, base.imageAssets),
        output: format === 'docx' || format === 'pdfa' ? { ...output, title: requested.replace(/\.(?:docx|pdf)$/i, '') || 'PDF' } : output,
      }, { ...options, signal })
      check()
      if (format !== 'docx') return new File([bytes], name, { type: mimeType })
      const candidate: unknown = JSON.parse(new TextDecoder('utf-8', { fatal: true }).decode(bytes))
      const model = pdfDocxDocument(candidate, unit.id)
      const writer = this.commands.createWriterClient()
      try {
        const written = await writer.exportModel('document', model, { format: 'docx', signal, modelRevision: revision,
          budget: options.budget, isCurrent: () => { check(); return true } })
        check()
        options.onMetrics?.(written.metrics)
        check()
        const { buffer, byteOffset, byteLength } = written.bytes
        const outputBytes = buffer instanceof ArrayBuffer ? new Uint8Array(buffer, byteOffset, byteLength) : new Uint8Array(written.bytes)
        return new File([outputBytes], name, { type: mimeType })
      } finally { writer.dispose() }
    } finally { unit.tasks.delete(controller) }
  }

  private async protectionOutput(unit: PdfUnit, options: PdfProtectionOutputOptions & PdfFilePermissionSettings,
    secrets?: { opening: Uint8Array<ArrayBuffer>; owner: Uint8Array<ArrayBuffer> }): Promise<File> {
    this.assert(unit, 'export')
    options.signal?.throwIfAborted()
    const base = capturePdfContent(unit)
    const access = base.information?.permissions
    if (access && !access.owner || !access && !secrets) throw new Error('PDF owner permission is required.')
    const permissions: PdfFilePermissionSettings = {}
    for (const key of ['modify', 'assemble', 'annotate', 'fill', 'copy', 'print', 'highQualityPrint'] as const) {
      const value = options[key]
      if (value === undefined) continue
      if (typeof value !== 'boolean') throw new TypeError('Invalid PDF protection permissions.')
      permissions[key] = value
    }
    const suffix = secrets ? 'protected' : 'unprotected'
    const requested = nameValue(options.fileName ?? `${unit.name.replace(/\.pdf$/i, '')}-${suffix}.pdf`).replace(/[\\/:*?"<>|]/g, '_')
    const name = /\.pdf$/i.test(requested) ? requested : `${requested}.pdf`
    this.assertCommandAvailable(secrets ? PDF_COMMANDS.protect : PDF_COMMANDS.removeProtection, unit.id)
    const revision = unit.revision, userId = this.commands.currentUserId
    const controller = new AbortController()
    unit.tasks.add(controller)
    const signal = options.signal ? AbortSignal.any([options.signal, controller.signal]) : controller.signal
    try {
      const bytes = await runNativePdf(this.nativeWorker(unit.id), unit.id, revision, {
        type: 'protection', remove: !secrets, permissions, source: base.source, sourcePassword: this.credentials.get(unit),
        openingCredential: secrets?.opening, ownerCredential: secrets?.owner,
        plan: pagePlan(base.pages, base.links, base.annotations), images: contentImageAssets(base.pages, base.imageAssets),
      }, { ...options, signal })
      signal.throwIfAborted()
      this.assertCommandAvailable(secrets ? PDF_COMMANDS.protect : PDF_COMMANDS.removeProtection, unit.id)
      this.assert(unit, 'export')
      if (unit.revision !== revision || this.commands.currentUserId !== userId) throw cancelPdfTask()
      return new File([bytes], name, { type: 'application/pdf' })
    } finally { unit.tasks.delete(controller) }
  }

  private async changePageFrame(unit: PdfUnit, change: PdfPageFrameChange, options: NativePdfTaskOptions): Promise<boolean> {
    this.assert(unit, 'edit')
    options.signal?.throwIfAborted()
    const base = capturePdfContent(unit)
    const pageIndex = base.pages.findIndex(page => page.id === change?.pageId)
    const page = base.pages[pageIndex]
    if (!page) throw new RangeError('PDF page not found.')
    let edit: NativePdfPageFrameEdit
    if (change.type === 'crop') {
      const bounds = change.bounds
      if (!Array.isArray(bounds) || bounds.length !== 4 || !bounds.every(value =>
        Number.isFinite(value) && value >= 0 && value <= 1) || bounds[0] >= bounds[2] || bounds[1] >= bounds[3]) {
        throw new RangeError('Invalid PDF page crop rectangle.')
      }
      if (bounds[0] === 0 && bounds[1] === 0 && bounds[2] === 1 && bounds[3] === 1) return false
      edit = { type: 'crop', pageIndex, bounds }
    } else if (change.type === 'resize') {
      const { width, height } = change
      if (![width, height].every(value => Number.isFinite(value) && value >= 1 && value <= 14_400)) {
        throw new RangeError('Invalid PDF paper dimensions.')
      }
      edit = { type: 'resize', pageIndex, width, height }
    } else throw new TypeError('Invalid PDF page frame change.')
    return this.applyNativeDocumentEdit(unit, base, { type: 'frame', edit }, options, PDF_COMMANDS.changePageFrame)
  }

  private async updateMetadata(unit: PdfUnit, patch: PdfMetadataPatch, options: NativePdfTaskOptions): Promise<boolean> {
    this.assert(unit, 'edit')
    options.signal?.throwIfAborted()
    if (!patch || typeof patch !== 'object' || Array.isArray(patch)) throw new TypeError('Invalid PDF metadata patch.')
    const normalized: Partial<Record<'title' | 'subject' | 'author' | 'keywords', string>> = {}
    const encoder = new TextEncoder()
    const base = capturePdfContent(unit)
    for (const key of ['title', 'subject', 'author', 'keywords'] as const) {
      const value = patch[key]
      if (value == null) continue
      if (typeof value !== 'string' || value.length > 16_384 || encoder.encode(value).length > 16_384) {
        throw new TypeError('Invalid PDF property value.')
      }
      if (value !== (base.information?.[key] ?? '')) normalized[key] = value
    }
    if (Object.keys(normalized).length === 0) return false
    return this.applyNativeDocumentEdit(unit, base, { type: 'metadata', patch: normalized }, options, PDF_COMMANDS.updateMetadata)
  }

  private async designFormFields(unit: PdfUnit, change: PdfFormDesignChange, options: NativePdfTaskOptions): Promise<boolean> {
    this.assert(unit, 'edit')
    options.signal?.throwIfAborted()
    const base = capturePdfContent(unit)
    const design = nativePdfFormDesign(change, base.pages)
    if (!design.fields.length && !design.removeFieldIds?.length) return false
    return this.applyNativeDocumentEdit(unit, base, { type: 'formDesign', design }, options, PDF_COMMANDS.designFormFields)
  }

  private async editOutline(unit: PdfUnit, changes: readonly PdfOutlineChange[], options: NativePdfTaskOptions): Promise<boolean> {
    this.assert(unit, 'assemble')
    options.signal?.throwIfAborted()
    const base = capturePdfContent(unit)
    const edits = nativePdfOutlineEdits(changes, base.pages)
    if (!edits.length) return false
    return this.applyNativeDocumentEdit(unit, base, { type: 'outline', edits }, options, PDF_COMMANDS.editOutline)
  }

  private async applyRedactions(unit: PdfUnit, selections: readonly PdfRedactionSelection[], options: NativePdfTaskOptions): Promise<boolean> {
    this.assert(unit, 'edit')
    options.signal?.throwIfAborted()
    const base = capturePdfContent(unit)
    if (!Array.isArray(selections) || selections.length > base.pages.length) throw new TypeError('Invalid PDF redaction pages.')
    const indexed = new Map(base.pages.map((page, index) => [page.id, { index, rotation: page.rotation }]))
    const used = new Set<string>()
    let count = 0
    const pages = (selections as readonly PdfRedactionSelection[]).map(({ pageId, regions, removeCoveredAnnotations, removeIntersectingObjects }): NativePdfRedactionPage => {
      if (removeCoveredAnnotations !== undefined && typeof removeCoveredAnnotations !== 'boolean') {
        throw new TypeError('Invalid PDF annotation redaction option.')
      }
      const page = indexed.get(pageId)
      if (!page || used.has(pageId) || !Array.isArray(regions) || !regions.length || regions.length > 256) {
        throw new TypeError('Invalid PDF redaction page.')
      }
      used.add(pageId)
      count += regions.length
      if (count > 4096) throw new RangeError('PDF redaction region limit exceeded.')
      if (removeIntersectingObjects !== undefined && (typeof removeIntersectingObjects !== 'boolean'
        || removeIntersectingObjects && regions.some(region => region?.textSelection))) throw new TypeError('Whole object removal requires area marks.')
      return { sourceIndex: page.index, rotation: page.rotation, ...(removeCoveredAnnotations ? { removeCoveredAnnotations } : {}),
        ...(removeIntersectingObjects ? { removeIntersectingObjects } : {}), regions: regions.map(region => {
        if (!region) throw new TypeError('Invalid PDF redaction region.')
        const { x, y, width, height, fill, textSelection } = region
        if (![x, y, width, height].every(Number.isFinite) || x < 0 || y < 0 || width <= 0 || height <= 0
          || x + width > 1.00000000001 || y + height > 1.00000000001
          || textSelection !== undefined && typeof textSelection !== 'boolean'
          || fill !== undefined && (!Array.isArray(fill) || fill.length !== 3
            || !fill.every(value => Number.isSafeInteger(value) && value >= 0 && value <= 255))) {
          throw new TypeError('Invalid PDF redaction bounds or fill.')
        }
        return { x, y, width: Math.min(1 - x, width), height: Math.min(1 - y, height),
          ...(textSelection ? { textSelection } : {}),
          ...(fill === undefined ? {} : { fill: [fill[0], fill[1], fill[2]] as const }) }
      }) }
    })
    return pages.length !== 0 && this.applyNativeDocumentEdit(unit, base, { type: 'redact', pages }, options, PDF_COMMANDS.applyRedactions)
  }

  private async applyOcr(unit: PdfUnit, selections: readonly PdfOcrSelection[], options: NativePdfTaskOptions): Promise<boolean> {
    this.assert(unit, 'edit')
    options.signal?.throwIfAborted()
    const base = capturePdfContent(unit)
    const known = new Set(base.information?.ocrPages)
    const pages = preparePdfOcr(selections, base.pages)
      .filter(result => result.spans.length > 0 || known.has(base.pages[result.sourceIndex]!.sourceIndex ?? -1))
    return pages.length > 0 && this.applyNativeDocumentEdit(unit, base, { type: 'ocr', pages }, options, PDF_COMMANDS.applyOcr)
  }

  private async recognizeText(unit: PdfUnit, options: PdfOcrOptions): Promise<boolean> {
    const recording = unit.recording.value
    return this.withRecognizedPages(unit, 'edit', options, ({ base, recognized, signal, check, selection, languages, dpi }) =>
      recognized.length > 0 ? this.applyNativeDocumentEdit(unit, base, { type: 'ocr', pages: recognized }, { ...options, signal }, PDF_COMMANDS.recognizeText, check,
        recording && unit.recording.value === recording
          ? { id: PDF_COMMANDS.recognizeText, params: { pageIds: selection.map(i => base.pages[i]!.id), languages, dpi } } : undefined) : false)
  }

  private async exportEditableOcr(unit: PdfUnit, options: PdfEditableOcrOptions): Promise<File | false> {
    return this.withRecognizedPages(unit, 'export', options, async ({ base, recognized, selection, revision, signal }) => {
      if (!recognized.some(page => page.spans.length)) return false
      const pages = editablePdfPagesFromOcr(base.pages, selection, recognized)
      const bytes = await runNativePdf(this.nativeWorker(unit.id), unit.id, revision,
        { type: 'write', source: null, plan: pagePlan(pages, new Map(), new Map()) }, { ...options, signal })
      const requested = nameValue(options.fileName ?? `${unit.name.replace(/\.pdf$/i, '')}-可编辑.pdf`).replace(/[\\/:*?"<>|]/g, '_')
      return new File([bytes], /\.pdf$/i.test(requested) ? requested : `${requested}.pdf`, { type: 'application/pdf' })
    })
  }

  private async withRecognizedPages<T>(unit: PdfUnit, action: 'edit' | 'export', options: PdfOcrOptions,
    finish: (result: { base: PdfContentState; recognized: readonly NativePdfOcrPage[]; selection: readonly number[];
      languages: readonly string[]; dpi: number; revision: number; signal: AbortSignal; check: () => void }) => T | Promise<T>): Promise<T> {
    this.assert(unit, action)
    this.assert(unit, 'copy')
    options.signal?.throwIfAborted()
    const services = officePluginsFor(this.commands), key = OFFICE_PLATFORM_SERVICES.pdfOcr
    const factory = services.findService(key), serviceOwner = services.serviceOwner(key)
    if (!factory) throw new Error('PDF text recognition is unavailable in this host.')
    const { dpi = 200, languages = ['eng'], mode = 'searchable', pageIds, onProgress } = options
    if (!Number.isSafeInteger(dpi) || dpi < 72 || dpi > 400 || mode !== 'searchable'
      || !Array.isArray(languages) || !languages.length || languages.length > 8 || new Set(languages).size !== languages.length
      || !languages.every(language => typeof language === 'string' && /^[a-z][a-z0-9_]{1,31}$/i.test(language))
      || onProgress !== undefined && typeof onProgress !== 'function') throw new TypeError('Invalid PDF recognition settings.')
    const base = capturePdfContent(unit)
    const revision = unit.revision, userId = this.commands.currentUserId
    const pages = nativePdfDownload('png', base.pages, { pageIds, dpi, includeAnnotations: false }).pages
    const controller = new AbortController()
    unit.tasks.add(controller)
    const signal = options.signal ? AbortSignal.any([options.signal, controller.signal]) : controller.signal
    const release = services.onServiceChanged(key, () => {
      if (services.serviceOwner(key) !== serviceOwner) controller.abort(cancelPdfTask())
    })
    const check = () => {
      signal.throwIfAborted()
      this.recognitionGuards.get(options)?.()
      this.assert(unit, action)
      this.assert(unit, 'copy')
      this.assertCommandAvailable(action === 'export' ? PDF_COMMANDS.exportEditableOcr : PDF_COMMANDS.recognizeText, unit.id)
      if (unit.revision !== revision || this.commands.currentUserId !== userId || services.serviceOwner(key) !== serviceOwner) throw cancelPdfTask()
    }
    try {
      check()
      const requestedLanguages = Object.freeze([...languages])
      const service = factory({ unitId: unit.id, languages: requestedLanguages, dpi })
      const recognized: NativePdfOcrPage[] = []
      const usage = { spans: 0, bytes: 0 }
      const previous = new Set(base.information?.ocrPages)
      try {
        for (const [index, page] of pages.entries()) {
          check()
          const target = base.pages[page.sourceIndex]!
          const usesSource = target.sourceIndex !== null || target.blankFrameSourceIndex !== undefined
          const plan = pagePlan([target], base.links, base.annotations)
          // The temporary native plan contains one page. OCR results still use the document index below.
          let rasterMetrics: Parameters<NonNullable<PdfOcrOptions['onMetrics']>>[0] | undefined
          const bytes = await runNativePdf(this.nativeWorker(unit.id), unit.id, revision,
            { type: 'download', source: usesSource ? base.source : null, sourcePassword: usesSource ? this.credentials.get(unit) : undefined,
              plan, images: contentImageAssets([target], base.imageAssets),
              output: { format: 'png', pages: [{ ...page, sourceIndex: 0, pageNumber: 1 }], dpi, includeAnnotations: false } }, { ...options, signal, onMetrics: value => { rasterMetrics = value } })
          check()
          const image = new Blob([bytes], { type: 'image/png' })
          if (rasterMetrics) options.onMetrics?.({ ...rasterMetrics, intermediateBlobs: { copies: 1, bytes: image.size } })
          check()
          const spans = await recognizePdfPage(service, image, signal)
          check()
          const result = preparePdfOcrPage(spans, page.sourceIndex, page.rotation, usage)
          if (result.spans.length || previous.has(target.sourceIndex ?? -1)) recognized.push(result)
          onProgress?.(index + 1, pages.length)
        }
      } finally { service.dispose() }
      check()
      if (action === 'edit') unit.tasks.delete(controller)
      const result = await finish({ base, recognized, selection: pages.map(page => page.sourceIndex), languages: requestedLanguages, dpi, revision, signal, check })
      if (action === 'export') check()
      return result
    } finally {
      unit.tasks.delete(controller)
      release.dispose()
    }
  }

  private async applyNativeDocumentEdit(unit: PdfUnit, base: PdfContentState,
    operation: { type: 'frame'; edit: NativePdfPageFrameEdit } | { type: 'metadata'; patch: PdfMetadataPatch }
      | { type: 'formDesign'; design: NativePdfFormDesign } | { type: 'outline'; edits: readonly NativePdfOutlineEdit[] }
      | { type: 'redact'; pages: readonly NativePdfRedactionPage[] } | { type: 'ocr'; pages: readonly NativePdfOcrPage[] },
    options: NativePdfTaskOptions, command: typeof PDF_COMMANDS[keyof typeof PDF_COMMANDS], additionalCheck?: () => void,
    recordedStep?: PdfSequenceStep): Promise<boolean> {
    const requiresAnnotation = operation.type === 'redact' && operation.pages.some(page => page.removeCoveredAnnotations)
    const action = operation.type === 'outline' ? 'assemble' : 'edit'
    const revision = unit.revision, userId = this.commands.currentUserId
    const controller = new AbortController()
    unit.tasks.add(controller)
    const signal = options.signal ? AbortSignal.any([options.signal, controller.signal]) : controller.signal
    const worker = this.nativeWorker(unit.id)
    const check = () => {
      signal.throwIfAborted()
      additionalCheck?.()
      this.assert(unit, action)
      if (requiresAnnotation) this.assert(unit, 'annotate')
      this.assertCommandAvailable(command, unit.id)
      if (unit.revision !== revision || unit.pages !== base.pages || this.commands.currentUserId !== userId) throw cancelPdfTask()
    }
    try {
      if (requiresAnnotation) check()
      const bytes = await runNativePdf(worker, unit.id, revision, {
        ...operation, source: base.source, sourcePassword: this.credentials.get(unit), plan: pagePlan(base.pages, base.links, base.annotations),
        images: contentImageAssets(base.pages, base.imageAssets),
      }, { ...options, signal })
      check()
      const source = new Blob([bytes], { type: 'application/pdf' })
      const inspection = await runNativePdf(worker, unit.id, revision, { type: 'inspect', source, sourcePassword: this.credentials.get(unit) }, { ...options, signal })
      check()
      if (inspection.pages.length !== base.pages.length) throw new Error('PDF edit changed the page count.')
      const pages = inspection.pages.map((geometry, sourceIndex) => ({ ...geometry, sourceIndex, id: base.pages[sourceIndex]!.id }))
      unit.tasks.delete(controller)
      const commit = () => {
        this.commitContent(unit, inspectedState(source, pages, inspection), action, check, requiresAnnotation)
        return true
      }
      return recordedStep ? this.recordAssetCommit(unit, recordedStep, undefined, commit) : commit()
    } finally { unit.tasks.delete(controller) }
  }

  private async printUnit(unit: PdfUnit, options: PdfPrintOptions, assertOwner?: () => void): Promise<boolean> {
    if (this.isPrinting()) return false
    const revision = unit.revision, userId = this.commands.currentUserId
    const controller = new AbortController()
    unit.tasks.add(controller)
    try {
      this.printing.value = true
      const prepared: PdfPrintOptions = { ...options,
        margins: options.margins && { ...options.margins },
        paperSize: options.paperSize && typeof options.paperSize === 'object' ? { ...options.paperSize } : options.paperSize }
      if (prepared.onPrepared !== undefined && typeof prepared.onPrepared !== 'function') throw new TypeError('Invalid PDF print callback.')
      const signal = prepared.signal ? AbortSignal.any([prepared.signal, controller.signal]) : controller.signal
      const check = () => {
        signal.throwIfAborted()
        this.assert(unit, 'print')
        assertOwner?.()
        this.assertCommandAvailable(PDF_COMMANDS.print, unit.id)
        if (unit.revision !== revision || this.commands.currentUserId !== userId) throw cancelPdfTask()
      }
      check()
      const pages = pdfPrintPages(unit.pages, prepared)
      return await outputNativePdfPrint(unit.name, pages, prepared, {
        signal, check,
        render: (pageId, workingBytes, scale) => {
          check()
          const sourceDpi = unit.information?.permissions?.highQualityPrint === false ? 72 : 150
          return this.renderPage(unit, pageId, { dpi: Math.max(1, Math.floor(sourceDpi * Math.min(scale, 1))),
            includeAnnotations: prepared.includeAnnotations, signal,
            budget: { maxWorkingBytes: workingBytes } })
        },
      })
    } finally {
      unit.tasks.delete(controller)
      this.printing.value = false
    }
  }

  private async searchUnit(unit: PdfUnit, query: string, options: PdfSearchOptions): Promise<PdfSearchOutcome> {
    this.assert(unit, 'view')
    options.signal?.throwIfAborted()
    if (typeof query !== 'string' || query.length > 1024
      || (options.matchCase !== undefined && typeof options.matchCase !== 'boolean')
      || (options.wholeWord !== undefined && typeof options.wholeWord !== 'boolean')) throw new TypeError('Invalid PDF search options.')
    if (new TextEncoder().encode(query).length > 1024) throw new RangeError('PDF search query is too long.')
    const revision = unit.revision, userId = this.commands.currentUserId
    const modified = unit.pages.some(page => page.textEdits?.length || page.contentObjects !== undefined)
    const pages = unit.pages.flatMap((page, index) => page.sourceIndex === null && !page.contentObjects?.length ? [] :
      [{ id: page.id, sourceIndex: modified ? index : page.sourceIndex!, rotation: page.rotation }])
    if (!query || !pages.length || !unit.source && !modified) return { matches: [], truncated: false }
    const controller = new AbortController()
    unit.tasks.add(controller)
    const signal = options.signal ? AbortSignal.any([options.signal, controller.signal]) : controller.signal
    try {
      const result = await runNativePdf(this.nativeWorker(unit.id), unit.id, revision,
        { type: 'search', source: unit.source, sourcePassword: this.credentials.get(unit), images: modified ? contentImageAssets(unit.pages, unit.imageAssets) : [],
          input: { query, matchCase: options.matchCase ?? false,
          wholeWord: options.wholeWord ?? false, pages: pages.map(({ sourceIndex, rotation }) => ({ sourceIndex, rotation })),
          ...(modified ? { plan: unit.pages.map(textPagePlan) } : {}) } },
        { ...options, signal })
      signal.throwIfAborted()
      this.assert(unit, 'view')
      if (unit.revision !== revision || userId !== this.commands.currentUserId) throw cancelPdfTask()
      const byIndex = new Map(pages.map(page => [page.sourceIndex, page.id]))
      return { truncated: result.truncated,
        matches: result.matches.map(({ sourceIndex, text, rectangles }) => ({ pageId: byIndex.get(sourceIndex)!, text, rectangles })) }
    } finally { unit.tasks.delete(controller) }
  }

  private async replaceUnit(unit: PdfUnit, query: string, replacement: string, options: PdfReplaceOptions): Promise<number> {
    this.assert(unit, 'edit')
    options.signal?.throwIfAborted()
    const edit = normalizePdfTextEdit({ query, replacement, matchCase: options.matchCase ?? false,
      wholeWord: options.wholeWord ?? false, occurrence: options.occurrence,
      joinAdjacentShows: true, joinFontChanges: true, joinTextStyles: true,
      ...(options.occurrence === undefined ? { unmanagedSourceOnly: true as const } : { joinFormPaints: true as const }) })
    const base = unit.pages, revision = unit.revision, userId = this.commands.currentUserId
    const ids = options.pageIds
    const selected = ids === undefined ? undefined : new Set(pdfSelectedPageIndices(base, ids))
    if (edit.occurrence !== undefined && (selected?.size ?? base.length) !== 1) throw new RangeError('Invalid PDF replacement page.')
    const candidates = base.filter((_, index) => !selected || selected.has(index)).map(page => {
      const native = this.nativeContentObjects(unit, page)
      const objects = storedContentObjects(page, native)
      const before = pdfTextEditsBeforeObjects(page)
      const protectedSourceIds = edit.occurrence === undefined ? [] : objects.filter(object => object.kind === PdfObjectKind.TEXT
        && object.id.startsWith('native-text-') && (object.locked || object.visible === false)).map(object => object.id)
      return { page, before, objects, protectedSourceIds, claimed: edit.unmanagedSourceOnly ? this.withSourceContentClaims(unit, page) : page,
        targets: pdfObjectReplacementTargets(objects, edit.occurrence === undefined ? native : before === (page.textEdits?.length ?? 0)) }
    }).filter(({ page, targets }) => page.sourceIndex !== null || targets.length > 0)
    if (!candidates.length) return 0
    const candidatePages = new Map(candidates.filter(({ page }) => page.sourceIndex !== null).map(({ page, claimed }) => [page.id, claimed]))
    const tentative = base.map(page => {
      const candidate = candidatePages.get(page.id)
      return candidate ? { ...candidate, textEdits: [...(page.textEdits ?? []), edit] } : page
    })
    validatePdfTextEdits(tentative)
    const controller = new AbortController()
    unit.tasks.add(controller)
    const signal = options.signal ? AbortSignal.any([options.signal, controller.signal]) : controller.signal
    try {
      const replacements = await runNativePdf(this.nativeWorker(unit.id), unit.id, revision,
        { type: 'replace', source: unit.source, sourcePassword: this.credentials.get(unit), pages: candidates.map(({ page, before, claimed, targets, protectedSourceIds }) => ({
          sourceIndex: page.sourceIndex, edits: [...(page.textEdits ?? []), edit],
          objects: targets,
          ...(protectedSourceIds.length ? { protectedSourceIds } : {}),
          ...(before ? { textEditsBeforeObjects: before } : {}),
          ...(claimed.sourceContentObjectIds === undefined ? {} : { sourceContentObjectIds: claimed.sourceContentObjectIds }),
        })) }, { ...options, signal })
      signal.throwIfAborted()
      this.assert(unit, 'edit')
      if (unit.revision !== revision || unit.pages !== base || this.commands.currentUserId !== userId) throw cancelPdfTask()
      const total = replacements.reduce((sum, entry) => sum + entry.count + (edit.occurrence !== undefined
        ? Number(entry.objects.length > 0) : countPdfObjectReplacements(entry.objects)), 0)
      if (!total) return 0
      const byId = new Map(candidates.map((candidate, index) => [candidate.page.id, { candidate, result: replacements[index]! }]))
      const next = base.map(page => {
        const changed = byId.get(page.id)
        if (!changed) return page
        const { candidate, result } = changed
        if (!result.count && !result.objects.length) return page
        const objects = new Map(result.objects.map(object => [object.id, object]))
        const updated = objects.size ? this.withContentObjects(unit, candidate.claimed, applyPdfObjectReplacements(candidate.objects, objects))
          : result.count ? candidate.claimed : page
        if (!result.count) return updated
        const textEdits = Object.freeze([...(page.textEdits ?? []), Object.freeze({ ...edit, expectedCount: result.count })])
        const sourceObjects = page.textEdits && this.sourceObjectsAfterTextEdits.get(page.textEdits)
        if (sourceObjects) this.sourceObjectsAfterTextEdits.set(textEdits, sourceObjects)
        return { ...updated, textEdits }
      })
      validateContentObjectEdits(next)
      // This task is complete before publication; publishing cancels any other
      // tasks based on the old revision, including an in-flight render.
      unit.tasks.delete(controller)
      this.commitPages(unit, next, 'edit', () => {
        signal.throwIfAborted()
        this.assertCommandAvailable(PDF_COMMANDS.replaceText, unit.id)
      })
      return total
    } finally { unit.tasks.delete(controller) }
  }

  private layoutContent(unit: PdfUnit, pageId: string, objectId: string,
    options: PdfContentLayoutOptions): Promise<readonly PdfContentRecordLayout[]>
  private layoutContent(unit: PdfUnit, pageId: string, objectId: string,
    options: PdfContentAutoFitOptions, mode: 'resizeShape'): Promise<PdfContentAutoFitLayout>
  private async layoutContent(unit: PdfUnit, pageId: string, objectId: string,
    options: PdfContentAutoFitOptions, mode?: 'resizeShape'): Promise<readonly PdfContentRecordLayout[] | PdfContentAutoFitLayout> {
    this.assert(unit, 'view')
    options.signal?.throwIfAborted()
    const page = unit.pages.find(page => page.id === pageId)
    const original = page && this.contentObjects(unit, pageId).find(object => object.id === objectId)
    if (!page || !original || !original.body && !(original.kind === PdfObjectKind.TEXT && !original.wordArt && options.body?.kind === PdfObjectKind.PARAGRAPH)) {
      throw new RangeError('PDF structured object not found.')
    }
    const object = { ...original, ...normalizeContentObject({ ...original, body: options.body ?? original.body }) }
    if (mode === 'resizeShape' && (object.autoFit !== 'resizeShape'
      || object.body?.kind !== PdfObjectKind.PARAGRAPH || object.kind !== PdfObjectKind.PARAGRAPH && object.kind !== PdfObjectKind.TEXT)) {
      throw new RangeError('PDF resizeShape auto-fit requires a paragraph story.')
    }
    const [left, top, right, bottom] = object.bounds
    const horizontal = (page.rotation - object.basisRotation) % 180 === 0
    const pageWidth = page.rotation % 180 === 0 ? page.width : page.height
    const pageHeight = page.rotation % 180 === 0 ? page.height : page.width
    const w = (right - left) * pageWidth, h = (bottom - top) * pageHeight
    const revision = unit.revision, userId = this.commands.currentUserId, controller = new AbortController()
    const signal = options.signal ? AbortSignal.any([options.signal, controller.signal]) : controller.signal
    unit.tasks.add(controller)
    try {
      const createWorker = this.nativeWorker(unit.id)
      let result: readonly PdfContentRecordLayout[] | PdfContentAutoFitLayout
      if (mode === 'resizeShape') {
        const authorBounds = rotateContentBounds(object.bounds, page.rotation, object.basisRotation)
        const authorHeight = object.basisRotation % 180 === 0 ? page.height : page.width
        const fit = await runNativePdf(createWorker, unit.id, revision, { type: 'contentAutoFitLayout', source: null,
          input: { object, width: horizontal ? w : h, height: horizontal ? h : w,
            autoFit: { maximumHeight: (1 - authorBounds[1]) * authorHeight, zoom: options.zoom ?? 1 } } }, { ...options, signal })
        const next: PdfAnnotationBounds = [authorBounds[0], authorBounds[1], authorBounds[2],
          Math.min(1, authorBounds[1] + fit.appliedHeight / authorHeight)]
        result = { ...fit, bounds: Object.freeze(rotateContentBounds(next, object.basisRotation, page.rotation)) }
      } else result = await runNativePdf(createWorker, unit.id, revision,
        { type: 'contentLayout', source: null, input: { object, width: horizontal ? w : h, height: horizontal ? h : w } }, { ...options, signal })
      signal.throwIfAborted()
      this.assert(unit, 'view')
      if (unit.revision !== revision || userId !== this.commands.currentUserId) throw cancelPdfTask()
      return result
    } finally { unit.tasks.delete(controller) }
  }

  private async readText(unit: PdfUnit, pageId: string, options: NativePdfTaskOptions): Promise<readonly PdfTextSpan[]> {
    this.assert(unit, 'copy')
    options.signal?.throwIfAborted()
    const page = unit.pages.find(candidate => candidate.id === pageId)
    if (!page) throw new RangeError('PDF text page not found.')
    const { sourceIndex, rotation } = page
    const materialized = !!page.textEdits?.length || page.contentObjects !== undefined
    if (!materialized && (!unit.source || sourceIndex === null) || sourceIndex === null && !page.contentObjects?.length) return []
    const revision = unit.revision, userId = this.commands.currentUserId
    const controller = new AbortController()
    unit.tasks.add(controller)
    const signal = options.signal ? AbortSignal.any([options.signal, controller.signal]) : controller.signal
    try {
      const spans = await runNativePdf(this.nativeWorker(unit.id), unit.id, revision,
        { type: 'text', source: unit.source, sourcePassword: this.credentials.get(unit), images: materialized ? contentImageAssets([page], unit.imageAssets) : [],
          page: materialized
          ? { sourceIndex: 0, rotation, plan: [textPagePlan(page)] }
          : { sourceIndex: sourceIndex!, rotation } }, { ...options, signal })
      signal.throwIfAborted()
      this.assert(unit, 'copy')
      if (unit.revision !== revision || this.commands.currentUserId !== userId) throw cancelPdfTask()
      return spans
    } finally { unit.tasks.delete(controller) }
  }
}

export type FPdfPageElement = FPdfTextBox | FPdfParagraph | FPdfList | FPdfTable | FPdfDivider | FPdfImage
  | FPdfChart | FPdfWordArt | FPdfAnnotation | FPdfShape

function pageElement(page: FPdfPage, object: PdfContentObject): FPdfPageElement | null {
  if (object.chart) return new FPdfChart(page, object.id)
  switch (object.kind) {
    case PdfObjectKind.TEXT: return object.wordArt ? new FPdfWordArt(page, object.id) : new FPdfTextBox(page, object.id)
    case PdfObjectKind.PARAGRAPH: return new FPdfParagraph(page, object.id)
    case PdfObjectKind.LIST: return new FPdfList(page, object.id)
    case PdfObjectKind.TABLE: return new FPdfTable(page, object.id)
    case PdfObjectKind.RECTANGLE: case PdfObjectKind.LINE: case PdfObjectKind.ELLIPSE: return new FPdfShape(page, object.id, object.kind)
    case PdfObjectKind.DIVIDER: return new FPdfDivider(page, object.id)
    case PdfObjectKind.IMAGE: return new FPdfImage(page, object.id)
    default: return null
  }
}

export class FPdfPage {
  private readonly pdf: FPdf
  readonly id: string

  constructor(pdf: FPdf, id: string) {
    this.pdf = pdf
    this.id = id
  }

  getId(): string { return this.id }
  getRevision(): number { return this.pdf.getRevision() }
  can(action: PdfCapability): boolean { return this.pdf.can(action) }
  getLabel(): string { return this.pdf.getPageLabel(this.id) }
  getIndex(): number { return this.pdf.getPages().findIndex(page => page.id === this.id) }
  getData(): Readonly<PdfPage & { index: number }> {
    return structuredClone({ ...this.getGeometry(), index: this.getIndex() })
  }
  getElementOrder(): readonly PdfElementSlot[] { return this.pdf.getElementOrder(this.id) }
  moveElement(layer: PdfElementLayer, id: string, index: number): boolean { return this.pdf.moveElement(this.id, layer, id, index) }
  getElements(): readonly FPdfPageElement[] {
    const content = this.getContentObjects(), annotations = this.getAnnotations()
    const objects = new Map(content.map(object => [object.id, object]))
    const result: FPdfPageElement[] = []
    for (const { layer, id } of pdfElementSlots(this.getGeometry().elementStack, content, annotations)) {
      const element = layer === 'content' ? pageElement(this, objects.get(id)!) : new FPdfAnnotation(this, id)
      if (element) result.push(element)
    }
    return result
  }
  getElementById(id: string): FPdfPageElement | null {
    const object = this.getContentObjects().find(item => item.id === id)
    if (object) return pageElement(this, object)
    return this.getAnnotations().some(item => item.id === id) ? new FPdfAnnotation(this, id) : null
  }
  getGeometry(): PdfPage {
    const page = this.pdf.getPages().find(candidate => candidate.id === this.id)
    if (!page) throw new RangeError('PDF page not found.')
    return page
  }
  getPaintedBounds(options?: NativePdfTaskOptions): Promise<PdfPaintedBounds | null> { return this.pdf.getPaintedBounds(this.id, options) }
  render(options?: PdfRenderOptions): Promise<PdfRenderedPage> { return this.pdf.renderPage(this.id, options) }
  rotate(degrees: 90 | -90 | 180): boolean { return this.pdf.changePages({ type: 'rotate', pageId: this.id, degrees }) }
  move(index: number): boolean { return this.pdf.changePages({ type: 'move', pageId: this.id, index }) }
  copyAsync(options?: NativePdfTaskOptions): Promise<PdfCopyPageOutcome | null> { return this.pdf.copyPageAsync(this.id, options) }
  remove(): boolean { return this.pdf.changePages({ type: 'delete', pageId: this.id }) }
  getLinks(): readonly PdfPageLink[] { return this.pdf.getLinks(this.id) }
  getTextSpans(options?: NativePdfTaskOptions): Promise<readonly PdfTextSpan[]> { return this.pdf.getPageText(this.id, options) }
  addLink(rectangle: PdfRectangle, target: PdfLinkAction): string | null { return this.pdf.addLink(this.id, rectangle, target) }
  moveLink(linkId: string, x: number, y: number): boolean { return this.pdf.moveLink(this.id, linkId, x, y) }
  updateLink(linkId: string, target: PdfLinkAction): boolean { return this.pdf.updateLink(this.id, linkId, target) }
  removeLink(linkId: string): boolean { return this.pdf.removeLink(this.id, linkId) }
  getAnnotations(): readonly PdfAnnotation[] { return this.pdf.getAnnotations(this.id) }
  addAnnotation(input: PdfAnnotationInput, insertion?: PdfContentObjectInsertion): string | null { return this.pdf.addAnnotation(this.id, input, insertion) }
  insertAnnotation(options: PdfAnnotationInsertOptions): FPdfAnnotation { return insertPdfAnnotation(this, options) }
  getAnnotationElements(): readonly FPdfAnnotation[] { return this.getAnnotations().map(item => new FPdfAnnotation(this, item.id)) }
  updateAnnotation(id: string, patch: Partial<PdfAnnotationInput>): boolean { return this.pdf.updateAnnotation(this.id, id, patch) }
  moveAnnotation(id: string, index: number): boolean { return this.pdf.moveAnnotation(this.id, id, index) }
  removeAnnotation(id: string): boolean { return this.pdf.removeAnnotation(this.id, id) }
  canClearInk(): boolean { return this.pdf.canClearInk(this.id) }
  clearInk(): boolean { return this.pdf.clearInk(this.id) }
  getFormFieldsInTabOrder(): readonly PdfFormField[] { return this.pdf.getFormFieldsInTabOrder(this.id) }
  getFormFields(): readonly PdfFormField[] { return this.pdf.getFormFields(this.id) }
  getFormActions(): readonly PdfFormAction[] { return this.pdf.getFormActions(this.id) }
  getContentObjects(): readonly PdfContentObject[] { return this.pdf.getContentObjects(this.id) }
  copyContentObjects(ids: readonly string[], options?: NativePdfTaskOptions): Promise<readonly PdfObjectClipboardData[] | null> {
    return this.pdf.copyContentObjects(this.id, ids, options)
  }
  pasteContentObjects(data: readonly PdfObjectClipboardData[], options?: NativePdfTaskOptions): Promise<readonly string[] | null> {
    return this.pdf.pasteContentObjects(this.id, data, options)
  }
  removeContentObjects(ids: readonly string[]): boolean { return this.pdf.removeContentObjects(this.id, ids) }
  copyContentObject(id: string, options?: NativePdfTaskOptions): Promise<PdfObjectClipboardData | null> {
    return this.pdf.copyContentObject(this.id, id, options)
  }
  pasteContentObject(data: PdfObjectClipboardData, options?: NativePdfTaskOptions): Promise<string | null> {
    return this.pdf.pasteContentObject(this.id, data, options)
  }
  addContentObject(input: PdfContentObjectInput, insertion?: PdfContentObjectInsertion): string | null { return this.pdf.addContentObject(this.id, input, insertion) }
  getDividers(): readonly FPdfDivider[] { return getPdfDividers(this) }
  insertDivider(options?: PdfDividerInsertOptions): FPdfDivider { return insertPdfDivider(this, options) }
  insertTextBox(options: PdfTextBoxInsertOptions): FPdfTextBox { return insertPdfTextBox(this, options) }
  getTextBoxes(): readonly FPdfTextBox[] { return getPdfTextBoxes(this) }
  getParagraphs(): readonly FPdfParagraph[] { return getPdfParagraphs(this) }
  insertParagraph(options: PdfParagraphInsertOptions): FPdfParagraph { return insertPdfParagraph(this, options) }
  getLists(): readonly FPdfList[] { return getPdfLists(this) }
  insertList(options: PdfListInsertOptions): FPdfList { return insertPdfList(this, options) }
  getContentLayout(objectId: string, options: PdfContentLayoutOptions = {}): Promise<readonly PdfContentRecordLayout[]> {
    return this.pdf.getContentLayout(this.id, objectId, options)
  }
  getTables(): readonly FPdfTable[] { return getPdfTables(this) }
  insertTable(options: PdfTableInsertOptions): FPdfTable { return insertPdfTable(this, options) }
  getWordArts(): readonly FPdfWordArt[] { return getPdfWordArts(this) }
  insertWordArt(options: PdfWordArtInsertOptions): FPdfWordArt { return insertPdfWordArt(this, options) }
  getCharts(): readonly FPdfChart[] { return getPdfCharts(this) }
  insertChart(data: PdfChartData, placement?: PdfPageElementPlacement): FPdfChart { return insertPdfChart(this, data, placement) }
  updateContentObject(id: string, patch: Partial<PdfContentObjectInput>): boolean { return this.pdf.updateContentObject(this.id, id, patch) }
  updateContentObjects(updates: readonly { id: string; patch: Partial<PdfContentObjectInput> }[]): boolean { return this.pdf.updateContentObjects(this.id, updates) }
  clearObjectFormatting(id: string): boolean {
    const object = this.getContentObjects().find(candidate => candidate.id === id)
    const patch = object && pdfClearFormattingPatch(object)
    return !!patch && this.updateContentObject(id, patch)
  }
  applyObjectFormattingFrom(id: string, sourcePageId: string, sourceObjectId: string): boolean {
    const source = this.pdf.getContentObjects(sourcePageId).find(candidate => candidate.id === sourceObjectId)
    const target = this.getContentObjects().find(candidate => candidate.id === id)
    const format = source && pdfObjectFormatting(source)
    const patch = target && format && pdfFormattingPatch(format, target)
    return !!patch && this.updateContentObject(id, patch)
  }
  removeContentObject(id: string): boolean { return this.pdf.removeContentObject(this.id, id) }
  moveContentObject(id: string, index: number): boolean { return this.pdf.moveContentObject(this.id, id, index) }
  cropImage(id: string, assetId: string, crop: PdfAnnotationBounds | null, revision?: number): boolean {
    return this.pdf.cropImage(this.id, id, assetId, crop, revision)
  }
  getShapes(): readonly FPdfShape[] {
    return this.getContentObjects().flatMap(item => !item.chart && (item.kind === PdfObjectKind.RECTANGLE || item.kind === PdfObjectKind.LINE || item.kind === PdfObjectKind.ELLIPSE)
      ? [new FPdfShape(this, item.id, item.kind)] : [])
  }
  getImages(): readonly FPdfImage[] {
    return this.getContentObjects().flatMap(object => object.kind === PdfObjectKind.IMAGE && object.image ? [new FPdfImage(this, object.id)] : [])
  }
  newImage(id?: string): FPdfImageBuilder
  newImage(existing: FPdfImage, options?: NativePdfTaskOptions): Promise<FPdfImageBuilder>
  newImage(existing: string | FPdfImage = pdfRecordId('office-object'), options?: NativePdfTaskOptions): FPdfImageBuilder | Promise<FPdfImageBuilder> {
    this.getGeometry()
    if (existing instanceof FPdfImage) return existing.toBuilder(options)
    return new FPdfImageBuilder(this.pdf.getId(), this.id, existing)
  }
  /** Worker inspection is asynchronous even for a detached descriptor. */
  async insertImage(info: PdfImageBuilderInfo, index?: number, options: NativePdfTaskOptions = {}): Promise<FPdfImage> {
    if (info?.unitId !== this.pdf.getId() || info.pageId !== this.id || !info.element) throw new TypeError('PDF image builder belongs to a different page.')
    const { id, source, imageSourceType, transform, crop, opacity } = info.element
    if (!contentObjectId(id) || !transform) throw new TypeError('Invalid PDF image builder element.')
    const { left, top, width, height, rotation, flipX, flipY } = transform
    if (![left, top, width, height, rotation].every(Number.isFinite) || width <= 0 || height <= 0) throw new RangeError('Invalid PDF image frame.')
    return this.insertImageAsync(source, { ...options, imageSourceType, id, index, left, top, width, height, rotation, flipX, flipY, crop: crop && { ...crop }, opacity })
  }
  async insertImageAsync(source: Blob | string, options: PdfImageInsertOptions & { readonly bounds?: PdfAnnotationBounds } = {}): Promise<FPdfImage> {
    const { bounds, ...settings } = options
    // The public builder path starts at the page origin. Explicit relative bounds and the
    // project's maxPageRatio opt-in continue to use the centered insertion contract.
    const placement = bounds === undefined && settings.maxPageRatio === undefined
      ? { ...settings, left: settings.left ?? 0, top: settings.top ?? 0 } : settings
    const id = await this.pdf.addImage(this.id, source, bounds, placement)
    if (!id) throw new Error('PDF image insertion was not accepted.')
    return new FPdfImage(this, id)
  }
  addImage(file: Blob | string, bounds?: PdfAnnotationBounds, options?: PdfImageInsertOptions): Promise<string | null> { return this.pdf.addImage(this.id, file, bounds, options) }
  addImageStamp(file: Blob, bounds?: PdfAnnotationBounds, options?: PdfImageStampOptions): Promise<string | null> {
    return this.pdf.addImageStamp(this.id, file, bounds, options)
  }
  addVisualSignature(file: Blob, bounds: PdfAnnotationBounds, method: PdfVisualSignatureMethod,
    options?: NativePdfTaskOptions): Promise<string | null> {
    return this.pdf.addVisualSignature(this.id, file, bounds, method, options)
  }
  replaceImage(id: string, file: Blob | string, options?: PdfImageSourceOptions): Promise<boolean> { return this.pdf.replaceImage(this.id, id, file, options) }
  crop(bounds: PdfAnnotationBounds, options?: NativePdfTaskOptions): Promise<boolean> {
    return this.pdf.changePageFrame({ type: 'crop', pageId: this.id, bounds }, options)
  }
  resize(width: number, height: number, options?: NativePdfTaskOptions): Promise<boolean> {
    return this.pdf.changePageFrame({ type: 'resize', pageId: this.id, width, height }, options)
  }
}

export function pdfUnitsFor(studio: OfficeStudio): PdfUnits {
  const owner = studio.authority
  if (owner.isDisposed) throw cancelPdfTask()
  const existing = registries.get(owner)
  if (existing) return existing
  const units = new PdfUnits(owner)
  registries.set(owner, units)
  return units
}

export function disposePdfUnitsFor(studio: OfficeStudio): void {
  const owner = studio.authority
  registries.get(owner)?.dispose()
  registries.delete(owner)
}

export function hasPdfUnitId(studio: OfficeStudio, id: string): boolean {
  return registries.get(studio.authority)?.hasId(id) ?? false
}

export function activePdfUnitId(studio: OfficeStudio): string | undefined {
  return pdfFocusFor(studio).value
}

export function deactivatePdfUnit(studio: OfficeStudio): void {
  if (studio.authority === studio) registries.get(studio)?.deactivate()
}

export function disposePdfUnit(studio: OfficeStudio, id: string): boolean {
  return registries.get(studio.authority)?.close(id) ?? false
}

export function capturePdfCommandTarget(studio: OfficeStudio, id: string, params: unknown) {
  const units = registries.get(studio.authority)
  if (Object.values(PDF_COMMANDS).some(command => command === id)) return units?.capture(id, params)
  const menu = units?.captureMenuTarget(params)
  menu?.()
  if (units && isPdfWorkbenchAction(id)) {
    const host = units.workbench.capture(params)
    const view = units.captureView(host.unitId)
    return { unitId: host.unitId, assertCurrent() { view.assertCurrent(); host.assertCurrent(); menu?.() } }
  }
  if (menu && params && typeof params === 'object' && 'unitId' in params && typeof params.unitId === 'string') {
    const unitId = params.unitId
    return { unitId, assertCurrent() { menu(); if (params.unitId !== unitId) throw cancelPdfTask() } }
  }
}
