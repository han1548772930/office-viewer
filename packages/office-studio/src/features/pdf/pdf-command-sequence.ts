import { assertPdfControlData } from './pdf-control-data.ts'
import type { PdfPageChange } from './pdf-page-plan.ts'
import type { PdfPageNumberChange } from './pdf-page-numbering.ts'
import type { PdfLinkTarget, PdfRectangle } from './pdf-link-model.ts'
import type { PdfAnnotationInput } from './pdf-annotation-model.ts'
import type { PdfContentObjectInput, PdfContentObjectInsertion } from './pdf-content-object-model.ts'
import type { PdfFormValue } from './pdf-form-model.ts'
import type { PdfFormSubmissionFormat } from './pdf-form-submission.ts'
import type { PdfCapability } from '../../api/pdf-facade.ts'

interface OnPage { pageId: string }
interface ObjectTarget extends OnPage { id: string }
interface LinkTarget extends OnPage { linkId: string }
interface PdfSequenceParameters {
  'pdf.command.change-pages': { change: PdfPageChange }
  'pdf.command.page-numbers': { change: PdfPageNumberChange }
  'pdf.command.add-link': OnPage & { rectangle: PdfRectangle; target: PdfLinkTarget }
  'pdf.command.update-link': LinkTarget & { target?: PdfLinkTarget; position?: Pick<PdfRectangle, 'x' | 'y'> }
  'pdf.command.remove-link': LinkTarget
  'pdf.command.add-annotation': OnPage & { input: PdfAnnotationInput; insertion?: PdfContentObjectInsertion }
  'pdf.command.update-annotation': ObjectTarget & { patch: Partial<PdfAnnotationInput> }
  'pdf.command.move-annotation': ObjectTarget & { index: number }
  'pdf.command.remove-annotation': ObjectTarget
  'pdf.command.clear-active-page-ink': OnPage
  'pdf.command.add-content-object': OnPage & { input: PdfContentObjectInput; insertion?: PdfContentObjectInsertion }
  'pdf.command.update-content-object': ObjectTarget & { patch: Partial<PdfContentObjectInput> }
  'pdf.command.move-content-object': ObjectTarget & { index: number }
  'pdf.command.remove-content-object': ObjectTarget
  'pdf.command.set-form-field-value': { fieldId: string; value: PdfFormValue }
  'pdf.command.clear-form-fields': { fieldIds?: readonly string[] }
  'pdf.command.reset-form-fields': { fieldIds?: readonly string[]; actionId?: string }
}
export type PdfSequenceCommand = keyof PdfSequenceParameters
export type PdfSequenceStep = { [K in PdfSequenceCommand]: Readonly<{ id: K; params: PdfSequenceParameters[K] }> }[PdfSequenceCommand]
export interface PdfSequenceRequest { readonly unitId: string; readonly steps: readonly PdfSequenceStep[] }
export interface PdfSequenceResult { readonly result: boolean; readonly index: number; readonly error?: unknown }
export interface PdfExtensionCapabilities {
  readonly plugins: readonly string[]
  readonly permissions: Readonly<Record<PdfCapability, boolean>>
  readonly commands: Readonly<Record<PdfSequenceCommand, boolean>>
  readonly sequenceEnabled: boolean
  readonly services: {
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
  'pdf.command.change-pages': ['change'], 'pdf.command.page-numbers': ['change'],
  'pdf.command.add-link': ['pageId', 'rectangle', 'target'], 'pdf.command.update-link': ['pageId', 'linkId', 'target', 'position'],
  'pdf.command.remove-link': ['pageId', 'linkId'], 'pdf.command.clear-active-page-ink': ['pageId'],
  'pdf.command.add-annotation': ['pageId', 'input', 'insertion'], 'pdf.command.update-annotation': ['pageId', 'id', 'patch'],
  'pdf.command.move-annotation': ['pageId', 'id', 'index'], 'pdf.command.remove-annotation': ['pageId', 'id'],
  'pdf.command.add-content-object': ['pageId', 'input', 'insertion'], 'pdf.command.update-content-object': ['pageId', 'id', 'patch'],
  'pdf.command.move-content-object': ['pageId', 'id', 'index'], 'pdf.command.remove-content-object': ['pageId', 'id'],
  'pdf.command.set-form-field-value': ['fieldId', 'value'], 'pdf.command.clear-form-fields': ['fieldIds'],
  'pdf.command.reset-form-fields': ['fieldIds', 'actionId'],
}
export const PDF_SEQUENCE_COMMANDS = Object.freeze(Object.keys(fields) as PdfSequenceCommand[])

export function pdfSequenceSnapshot(value: unknown): PdfSequenceRequest {
  assertPdfControlData(value, true)
  const input = value as PdfSequenceRequest
  if (!input || typeof input.unitId !== 'string' || !input.unitId.trim() || !Array.isArray(input.steps) || !input.steps.length
    || Object.keys(input).some(key => key !== 'unitId' && key !== 'steps')) throw new TypeError('Invalid PDF sequence.')
  for (const step of input.steps as readonly PdfSequenceStep[]) {
    if (!step || typeof step.id !== 'string' || !Object.hasOwn(fields, step.id) || Object.keys(step).length !== 2
      || !step.params || typeof step.params !== 'object' || Array.isArray(step.params)
      || Object.keys(step.params).some(key => !fields[step.id].includes(key))) throw new TypeError('Invalid PDF sequence step.')
  }
  return structuredClone(input)
}
