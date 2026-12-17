import { PdfAnnotationType, PdfFieldValueKind, PdfObjectKind } from './pdf-kinds.ts'
import { assertPdfControlData } from './pdf-control-data.ts'
import { normalizeContentObject } from './pdf-content-object-model.ts'
import { normalizePdfFormValue } from './pdf-form-model.ts'
import { normalizePdfLinkTarget } from './pdf-link-model.ts'
import { validatePdfPageNumberSettings } from './pdf-page-numbering.ts'
import { MAX_PDF_NOTE_BYTES } from './pdf-annotation-model.ts'
import type { PdfSequenceStep } from './pdf-command-sequence.ts'

/** Address the original step even after reordering. Identities, assets, mentions,
 * target kinds, permissions and review transitions cannot be patched here. */
export type PdfRecordingParameter = { index: number } & (
  | { field: 'degrees'; value: 90 | -90 | 180 }
  | { field: 'start'; value: number }
  | { field: 'url' | 'text' | 'content' | 'objectText'; value: string }
  | { field: 'button'; value: string | null }
  | { field: 'choice'; value: readonly string[] }
)

export function recordingParameter(step: PdfSequenceStep, index: number): PdfRecordingParameter | undefined {
  switch (step.id) {
    case 'pdf.command.change-pages': {
      const change = step.params.change
      if (change.type === 'rotate' || change.type === 'rotate-many') return { index, field: 'degrees', value: change.degrees }
      break
    }
    case 'pdf.command.page-numbers':
      if (step.params.change.type === 'apply') return { index, field: 'start', value: step.params.change.settings.start }
      break
    case 'pdf.command.add-link': case 'pdf.command.update-link':
      if (step.params.target?.kind === 'uri') return { index, field: 'url', value: step.params.target.url }
      break
    case 'pdf.command.set-form-field-value': {
      const value = step.params.value
      if (value.kind === PdfFieldValueKind.TEXT) return { index, field: 'text', value: value.text }
      if (value.kind === PdfFieldValueKind.BUTTON) return { index, field: 'button', value: value.name }
      if (value.kind === PdfFieldValueKind.CHOICE) return { index, field: 'choice', value: [...value.values] }
      break
    }
    case 'pdf.command.add-content-object': {
      const input = step.params.input
      if (input.kind === PdfObjectKind.TEXT && !input.body && !input.wordArt) return { index, field: 'objectText', value: input.text ?? '' }
      break
    }
    case 'pdf.command.add-annotation': {
      const input = step.params.input
      if (input.kind === PdfAnnotationType.TEXT && !input.reviewState && !input.mentions?.length) return { index, field: 'content', value: input.content ?? '' }
    }
  }
}

function changed(step: PdfSequenceStep, edit: PdfRecordingParameter): PdfSequenceStep {
  const { value, field } = edit
  if (recordingParameter(step, edit.index)?.field !== field) throw new RangeError('该步骤不支持此参数。')
  if (field === 'degrees' && step.id === 'pdf.command.change-pages' && (value === 90 || value === -90 || value === 180)) {
    const change = step.params.change
    if (change.type === 'rotate' || change.type === 'rotate-many') return { ...step, params: { change: { ...change, degrees: value } } }
  }
  if (field === 'start' && step.id === 'pdf.command.page-numbers' && step.params.change.type === 'apply') {
    const change = step.params.change, settings = { ...change.settings, start: value }
    validatePdfPageNumberSettings(settings, change.pageIds.length)
    return { ...step, params: { change: { ...change, settings } } }
  }
  if (step.id === 'pdf.command.set-form-field-value' && (field === PdfFieldValueKind.BUTTON || field === PdfFieldValueKind.CHOICE)) {
    const normalized = normalizePdfFormValue(field === PdfFieldValueKind.BUTTON ? { kind: 'button', name: value } : { kind: 'choice', values: value })
    return { ...step, params: { ...step.params, value: normalized } }
  }
  if (typeof value === 'string') {
    if (field === 'objectText' && step.id === 'pdf.command.add-content-object') {
      const input = { ...step.params.input, text: value }
      normalizeContentObject(input)
      return { ...step, params: { ...step.params, input } }
    }
    if (field === 'url') {
      const target = normalizePdfLinkTarget({ kind: 'uri', url: value })
      if (step.id === 'pdf.command.add-link') return { ...step, params: { ...step.params, target } }
      if (step.id === 'pdf.command.update-link') return { ...step, params: { ...step.params, target } }
    }
    if (field === PdfFieldValueKind.TEXT && step.id === 'pdf.command.set-form-field-value') {
      return { ...step, params: { ...step.params, value: normalizePdfFormValue({ kind: 'text', text: value }) } }
    }
    if (field === 'content' && step.id === 'pdf.command.add-annotation' && new TextEncoder().encode(value).length <= MAX_PDF_NOTE_BYTES) {
      return { ...step, params: { ...step.params, input: { ...step.params.input, content: value } } }
    }
  }
  throw new RangeError('录制步骤的参数无效或超出范围。')
}

export function recordingParameters(steps: readonly PdfSequenceStep[], order: readonly number[], edits: readonly PdfRecordingParameter[]) {
  assertPdfControlData(edits, true)
  if (!Array.isArray(edits)) throw new TypeError('录制参数列表无效。')
  const remaining = new Set(order), result = steps.slice()
  for (const edit of edits as readonly PdfRecordingParameter[]) {
    if (!edit || !Number.isSafeInteger(edit.index) || !remaining.delete(edit.index)
      || Object.keys(edit).some(key => !['index', 'field', 'value'].includes(key))) throw new RangeError('录制步骤缺失、重复或参数不匹配。')
    result[edit.index] = changed(steps[edit.index]!, edit)
  }
  if (edits.length) assertPdfControlData({ unitId: 'recording', steps: order.map(i => result[i]) }, true)
  return result
}
