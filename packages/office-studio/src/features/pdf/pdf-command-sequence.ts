import { recordingParameters, type PdfRecordingParameter } from './pdf-recording-parameters.ts'
import { assertPdfControlData, pdfControlSize } from './pdf-control-data.ts'
import type { PdfImageCropCommandParams } from './pdf-image-crop.ts'
import type { PdfPageChange } from './pdf-page-plan.ts'
import type { PdfPageNumberChange } from './pdf-page-numbering.ts'
import type { PdfLinkAction, PdfRectangle } from './pdf-link-model.ts'
import type { PdfAnnotationInput } from './pdf-annotation-model.ts'
import { MAX_PDF_IMAGE_ASSETS, MAX_PDF_IMAGE_BYTES, type PdfContentImageAsset, type PdfContentObjectInput, type PdfContentObjectInsertion } from './pdf-content-object-model.ts'
import type { PdfFormValue } from './pdf-form-model.ts'
import type { PdfFormSubmissionFormat } from './pdf-form-submission.ts'
import type { PdfCapability } from '../../api/pdf-facade.ts'

interface OnPage { pageId: string }
interface ObjectTarget extends OnPage { id: string }
interface LinkTarget extends OnPage { linkId: string }
interface PdfSequenceParameters {
  'pdf.command.recognize-text': { pageIds: readonly string[]; languages: readonly string[]; dpi: number }
  'pdf.command.change-pages': { change: PdfPageChange }
  'pdf.command.page-numbers': { change: PdfPageNumberChange }
  'pdf.command.add-link': OnPage & { rectangle: PdfRectangle; target: PdfLinkAction }
  'pdf.command.update-link': LinkTarget & { target?: PdfLinkAction; position?: Pick<PdfRectangle, 'x' | 'y'> }
  'pdf.command.remove-link': LinkTarget
  'pdf.command.add-annotation': OnPage & { input: PdfAnnotationInput; insertion?: PdfContentObjectInsertion }
  'pdf.command.update-annotation': ObjectTarget & { patch: Partial<PdfAnnotationInput> }
  'pdf.command.move-element': ObjectTarget & { layer: 'content' | 'annotation'; index: number }
  'pdf.command.move-annotation': ObjectTarget & { index: number }
  'pdf.command.remove-annotation': ObjectTarget
  'pdf.command.clear-active-page-ink': OnPage
  'pdf.command.add-content-object': OnPage & { input: PdfContentObjectInput; insertion?: PdfContentObjectInsertion }
  'pdf.command.update-content-object': ObjectTarget & { patch: Partial<PdfContentObjectInput>; replacementAssetId?: string }
  'pdf.command.crop-image': Omit<PdfImageCropCommandParams, 'unitId' | 'revision'>
  'pdf.command.move-content-object': ObjectTarget & { index: number }
  'pdf.command.remove-content-object': ObjectTarget
  'pdf.command.set-form-field-value': { fieldId: string; value: PdfFormValue }
  'pdf.command.clear-form-fields': { fieldIds?: readonly string[] }
  'pdf.command.reset-form-fields': { fieldIds?: readonly string[]; actionId?: string }
}
export type PdfSequenceCommand = keyof PdfSequenceParameters
export type PdfSequenceStep = { [K in PdfSequenceCommand]: Readonly<{ id: K; params: PdfSequenceParameters[K]; resultId?: string }> }[PdfSequenceCommand]
export interface PdfSequenceRequest { readonly unitId: string; readonly steps: readonly PdfSequenceStep[] }
export interface PdfSequenceResult { readonly result: boolean; readonly index: number; readonly error?: unknown }
export interface PdfExtensionCapabilities {
  readonly plugins: readonly string[]
  readonly permissions: Readonly<Record<PdfCapability, boolean>>
  readonly commands: Readonly<Record<PdfSequenceCommand, boolean>>
  readonly sequenceEnabled: boolean
  readonly asyncSequenceEnabled: boolean
  readonly recordingEnabled: boolean
  readonly recording: boolean
  readonly services: {
    readonly pdfSigner: boolean
    readonly uuidImageResolver: boolean
    readonly ocr: boolean
    readonly formSubmission: 'host' | 'browser'
    readonly formats: readonly PdfFormSubmissionFormat[]
    readonly supportsPdfGetBody: boolean
  }
}

// Only synchronous editor commands. A document cannot supply code, a new
// unit, an output destination, another sequence or arbitrary plugin commands.
const fields: Record<PdfSequenceCommand, readonly string[]> = {
  'pdf.command.recognize-text': ['pageIds', 'languages', 'dpi'],
  'pdf.command.change-pages': ['change'], 'pdf.command.page-numbers': ['change'],
  'pdf.command.add-link': ['pageId', 'rectangle', 'target'], 'pdf.command.update-link': ['pageId', 'linkId', 'target', 'position'],
  'pdf.command.remove-link': ['pageId', 'linkId'], 'pdf.command.clear-active-page-ink': ['pageId'],
  'pdf.command.add-annotation': ['pageId', 'input', 'insertion'], 'pdf.command.update-annotation': ['pageId', 'id', 'patch'],
  'pdf.command.move-element': ['pageId', 'layer', 'id', 'index'],
  'pdf.command.move-annotation': ['pageId', 'id', 'index'], 'pdf.command.remove-annotation': ['pageId', 'id'],
  'pdf.command.add-content-object': ['pageId', 'input', 'insertion'], 'pdf.command.update-content-object': ['pageId', 'id', 'patch', 'replacementAssetId'],
  'pdf.command.crop-image': ['pageId', 'objectId', 'assetId', 'crop'],
  'pdf.command.move-content-object': ['pageId', 'id', 'index'], 'pdf.command.remove-content-object': ['pageId', 'id'],
  'pdf.command.set-form-field-value': ['fieldId', 'value'], 'pdf.command.clear-form-fields': ['fieldIds'],
  'pdf.command.reset-form-fields': ['fieldIds', 'actionId'],
}
export const PDF_SEQUENCE_COMMANDS = Object.freeze(Object.keys(fields) as PdfSequenceCommand[])

const creates = new Set<PdfSequenceCommand>(['pdf.command.add-link', 'pdf.command.add-annotation', 'pdf.command.add-content-object'])

/** Identifiers in a source PDF can be reused across pages and layers. */
export function pdfSequenceIdentity(step: PdfSequenceStep, id: string): string {
  const params = step.params
  if (step.id === 'pdf.command.change-pages') return JSON.stringify(['page', id])
  if (!('pageId' in params) || typeof params.pageId !== 'string' || !params.pageId.trim()) throw new TypeError('Missing PDF sequence page.')
  const layer = 'layer' in params ? params.layer : step.id.endsWith('-link') ? 'link'
    : step.id.endsWith('-annotation') ? 'annotation' : 'content'
  return JSON.stringify([params.pageId, layer, id])
}

export function pdfSequenceSnapshot(value: unknown): PdfSequenceRequest {
  assertPdfControlData(value, true)
  const input = value as PdfSequenceRequest
  if (!input || typeof input.unitId !== 'string' || !input.unitId.trim() || !Array.isArray(input.steps) || !input.steps.length
    || Object.keys(input).some(key => key !== 'unitId' && key !== 'steps')) throw new TypeError('Invalid PDF sequence.')
  const outputIds = new Set<string>()
  for (const step of input.steps as readonly PdfSequenceStep[]) {
    if (!step || typeof step.id !== 'string' || !Object.hasOwn(fields, step.id)
      || Object.keys(step).some(field => field !== 'id' && field !== 'params' && field !== 'resultId')
      || !step.params || typeof step.params !== 'object' || Array.isArray(step.params)
      || Object.keys(step.params).some(key => !fields[step.id].includes(key))) throw new TypeError('Invalid PDF sequence step.')
    if (step.id === 'pdf.command.recognize-text') {
      const { pageIds, languages, dpi } = step.params
      if (!Array.isArray(pageIds) || !pageIds.length || pageIds.some(id => typeof id !== 'string' || !id.trim())
        || new Set(pageIds).size !== pageIds.length || !Array.isArray(languages) || !languages.length || languages.length > 8
        || new Set(languages).size !== languages.length || !languages.every(language => typeof language === 'string' && /^[a-z][a-z0-9_]{1,31}$/i.test(language))
        || !Number.isSafeInteger(dpi) || dpi < 72 || dpi > 400) throw new TypeError('Invalid recorded PDF recognition settings.')
    }
    if (step.resultId !== undefined) {
      if ((!creates.has(step.id) && !(step.id === 'pdf.command.change-pages' && step.params.change?.type === 'insert'
        && step.resultId === step.params.change.id))
        || typeof step.resultId !== 'string' || !step.resultId.trim() || step.resultId.length > 256 || outputIds.has(pdfSequenceIdentity(step, step.resultId))) {
        throw new TypeError('Invalid PDF sequence result identity.')
      }
      outputIds.add(pdfSequenceIdentity(step, step.resultId))
    }
  }
  return structuredClone(input)
}

/** Reorder or trim a captured sequence without rebinding its new objects to
 * existing document objects. Indices refer to the original, unedited take. */
export function editPdfRecording(steps: readonly PdfSequenceStep[], order: readonly number[],
  edits: readonly PdfRecordingParameter[] = []): readonly PdfSequenceStep[] {
  const original = pdfSequenceSnapshot({ unitId: 'recording', steps }).steps
  assertPdfControlData(order, true)
  if (!Array.isArray(order) || !order.length || new Set(order).size !== order.length
    || order.some(i => !Number.isSafeInteger(i) || i < 0 || i >= original.length)) throw new RangeError('录制步骤无效。')
  const source = recordingParameters(original, order, edits)
  const producers = new Map<string, number>()
  const replacementKey = (step: PdfSequenceStep, id: string, asset: string) =>
    JSON.stringify(['replacement', pdfSequenceIdentity(step, id), asset])
  for (const [index, step] of source.entries()) {
    if (step.resultId) producers.set(pdfSequenceIdentity(step, step.resultId), index)
    if (step.id === 'pdf.command.update-content-object' && step.params.replacementAssetId) {
      producers.set(replacementKey(step, step.params.id, step.params.replacementAssetId), index)
    }
  }
  const accepted = new Set<number>()
  const removed = new Set<string>()
  const currentImages = new Map<string, string>()
  return order.map((index: number) => {
    const step = source[index]!, params = step.params
    function requireProducer(key: string): void {
      if (removed.has(key)) throw new RangeError(`原第 ${index + 1} 步引用的页面或对象已删除。`)
      const producer = producers.get(key)
      if (producer !== undefined && !accepted.has(producer)) {
        throw new RangeError(`请将原第 ${producer + 1} 步保留在原第 ${index + 1} 步之前。`)
      }
    }
    const page = (id: string) => requireProducer(JSON.stringify(['page', id]))
    if ('pageId' in params) page(params.pageId)
    if ('pageIds' in params) params.pageIds.forEach(page)
    if ('target' in params && params.target?.kind === 'page') page(params.target.pageId)
    if ('change' in params) {
      const change = params.change
      if (change.type === 'insert') {
        if (change.inheritFromPageId) page(change.inheritFromPageId)
      } else if ('pageIds' in change) change.pageIds.forEach(page)
      else page(change.pageId)
    }
    if ('id' in params) requireProducer(pdfSequenceIdentity(step, params.id))
    if ('objectId' in params) requireProducer(pdfSequenceIdentity(step, params.objectId))
    function requireImage(id: string, assetId: string) {
      requireProducer(replacementKey(step, id, assetId))
      const key = pdfSequenceIdentity(step, id)
      const active = currentImages.get(key)
      if (active !== undefined && active !== assetId) throw new RangeError(`原第 ${index + 1} 步引用的图片已被替换。`)
      currentImages.set(key, assetId)
    }
    if (step.id === 'pdf.command.add-content-object' && step.resultId && step.params.input.image) {
      currentImages.set(pdfSequenceIdentity(step, step.resultId), step.params.input.image.assetId)
    }
    if (step.id === 'pdf.command.crop-image') requireImage(step.params.objectId, step.params.assetId)
    if (step.id === 'pdf.command.update-content-object') {
      const { replacementAssetId, patch, id } = step.params
      if (replacementAssetId !== undefined) {
        if (!replacementAssetId || patch.image?.assetId !== replacementAssetId || patch.image.visualSignature) {
          throw new RangeError('替换图片与录制资源不一致。')
        }
        currentImages.set(pdfSequenceIdentity(step, id), replacementAssetId)
      } else if (patch.image) requireImage(id, patch.image.assetId)
    }
    if ('linkId' in params) requireProducer(pdfSequenceIdentity(step, params.linkId))
    if (step.id === 'pdf.command.add-annotation' && step.params.input.parentId) {
      requireProducer(pdfSequenceIdentity(step, step.params.input.parentId))
    }
    if (step.id === 'pdf.command.update-annotation' && step.params.patch.parentId) {
      requireProducer(pdfSequenceIdentity(step, step.params.patch.parentId))
    }
    if (step.id === 'pdf.command.change-pages') {
      const change = step.params.change
      if (change.type === 'delete') removed.add(pdfSequenceIdentity(step, change.pageId))
      if (change.type === 'delete-many') {
        for (const pageId of change.pageIds) removed.add(pdfSequenceIdentity(step, pageId))
      }
    } else if (step.id === 'pdf.command.remove-link') {
      removed.add(pdfSequenceIdentity(step, step.params.linkId))
    } else if (step.id === 'pdf.command.remove-content-object' || step.id === 'pdf.command.remove-annotation') {
      removed.add(pdfSequenceIdentity(step, step.params.id))
    }
    accepted.add(index)
    return step
  })
}

/** Work only on the private snapshot. Page aliases also apply to link destinations. */
export class PdfSequenceBindings {
  private readonly pages = new Map<string, string>()
  private readonly objects = new Map<string, string>()
  private readonly resolvePage = (id: string) => this.pages.get(id) ?? id

  prepare(step: PdfSequenceStep, unitId: string, newPage: () => string) {
    const params = { ...step.params, unitId }
    if ('id' in params) params.id = this.objects.get(pdfSequenceIdentity(step, params.id)) ?? params.id
    if ('linkId' in params) params.linkId = this.objects.get(pdfSequenceIdentity(step, params.linkId)) ?? params.linkId
    if ('objectId' in params) params.objectId = this.objects.get(pdfSequenceIdentity(step, params.objectId)) ?? params.objectId
    if ('insertion' in params && params.insertion?.id && step.resultId === params.insertion.id) {
      // A requested id identifies the recorded object, not its new copy.
      params.insertion = { index: params.insertion.index }
    }
    if ('input' in params && 'parentId' in params.input && params.input.parentId) {
      const parentId = this.objects.get(pdfSequenceIdentity(step, params.input.parentId))
      if (parentId) params.input = { ...params.input, parentId }
    }
    if ('patch' in params && 'parentId' in params.patch && params.patch.parentId) {
      const parentId = this.objects.get(pdfSequenceIdentity(step, params.patch.parentId))
      if (parentId) params.patch = { ...params.patch, parentId }
    }
    if ('pageId' in params) params.pageId = this.resolvePage(params.pageId)
    if ('pageIds' in params) params.pageIds = params.pageIds.map(this.resolvePage)
    if ('target' in params && params.target?.kind === 'page') params.target = { ...params.target, pageId: this.resolvePage(params.target.pageId) }
    if ('change' in params) {
      const change = params.change
      if (change.type === 'insert') {
        if (change.inheritFromPageId) change.inheritFromPageId = this.resolvePage(change.inheritFromPageId)
        if (step.resultId) {
          change.id = newPage()
          this.pages.set(step.resultId, change.id)
        }
      } else if ('pageIds' in change) change.pageIds = change.pageIds.map(this.resolvePage)
      else change.pageId = this.resolvePage(change.pageId)
    }
    return params
  }

  accept(step: PdfSequenceStep, result: unknown): void {
    if (!step.resultId || step.id === 'pdf.command.change-pages') return
    if (typeof result !== 'string' || !result) throw new TypeError('Missing PDF sequence result.')
    this.objects.set(pdfSequenceIdentity(step, step.resultId), result)
  }
}

export type RecordedPdfImage = Readonly<{ asset: PdfContentImageAsset } & (
  | { kind: 'stamp' }
  | { kind: 'image'; width: number; height: number }
  | { kind: 'replacement'; width: number; height: number; imageSourceType?: NonNullable<PdfContentObjectInput['image']>['imageSourceType'] }
)>

/** Revision gaps invalidate the entire recording, including undo, remote
 * updates and unsupported commands. Image assets remain local to this unit. */
export class PdfCommandRecording {
  private readonly steps: PdfSequenceStep[] = []
  // Blobs stay in the owning studio. No URL, credentials, binary data or
  // re-fetch instructions are included in the portable control DTO.
  readonly images = new Map<string, RecordedPdfImage>()
  private imageBytes = 0
  private work = 0
  private bytes = 0
  readonly unitId: string
  readonly user: string
  revision: number
  readonly pages: readonly string[]
  readonly fields: readonly string[]
  constructor(unitId: string, user: string, revision: number, pages: readonly string[], fields: readonly string[]) {
    this.pages = pages
    this.fields = fields
    this.unitId = unitId
    this.user = user
    this.revision = revision
  }

  append(input: PdfSequenceStep, result: unknown, asset?: PdfContentImageAsset): void {
    if (asset && !this.images.has(asset.id)) {
      if (this.images.size >= MAX_PDF_IMAGE_ASSETS || this.imageBytes + asset.blob.size > MAX_PDF_IMAGE_BYTES) {
        throw new RangeError('PDF recording exceeds its image budget.')
      }
      if (input.id === 'pdf.command.add-content-object' && input.params.input.image?.assetId === asset.id) {
        const { width, height } = input.params.input.image
        this.images.set(asset.id, { asset, kind: 'image', width, height })
      } else if (input.id === 'pdf.command.update-content-object' && input.params.replacementAssetId === asset.id
        && input.params.patch.image?.assetId === asset.id && !input.params.patch.image.visualSignature) {
        const { width, height, imageSourceType } = input.params.patch.image
        this.images.set(asset.id, { asset, kind: 'replacement', width, height, ...(imageSourceType && { imageSourceType }) })
      } else if (input.id === 'pdf.command.add-annotation' && input.params.input.stampImageAssetId === asset.id) {
        this.images.set(asset.id, { asset, kind: 'stamp' })
      } else throw new TypeError('Unmatched PDF recording resource.')
      this.imageBytes += asset.blob.size
    }
    const resultId = input.id === 'pdf.command.change-pages' && input.params.change.type === 'insert'
      ? input.params.change.id : creates.has(input.id) && typeof result === 'string' ? result : undefined
    const step = resultId === undefined ? input : { ...input, resultId }
    const size = pdfControlSize(step, true)
    if (this.work + size.work > 100_000 || this.bytes + size.bytes > 16 * 1024 * 1024) {
      throw new RangeError('PDF recording exceeds its control budget.')
    }
    this.steps.push(step)
    this.revision++
    this.work += size.work
    this.bytes += size.bytes
  }

  finish(): readonly PdfSequenceStep[] {
    return this.steps.length ? pdfSequenceSnapshot({ unitId: this.unitId, steps: this.steps }).steps : []
  }
}
