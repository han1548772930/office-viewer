import { assertPdfControlData } from './pdf-control-data.ts'
import { changePdfPages, type PdfPage } from './pdf-page-plan.ts'
import { editPdfRecording, pdfSequenceIdentity, type PdfSequenceStep, type RecordedPdfImage } from './pdf-command-sequence.ts'
import type { PdfRecordingParameter } from './pdf-recording-parameters.ts'
import type { PdfFormField } from './pdf-form-model.ts'

export interface PdfRecordingMapping {
  readonly pages: Readonly<Record<string, string>>
  readonly fields?: Readonly<Record<string, string>>
  readonly order?: readonly number[]
  readonly edits?: readonly PdfRecordingParameter[]
}

export interface PdfRecordingSource {
  readonly unitId: string
  readonly name: string
  readonly revision: number
  readonly pages: readonly string[]
  readonly fields: readonly string[]
  readonly stepCount: number
}

export interface PdfRecordingTake {
  readonly steps: readonly PdfSequenceStep[]
  readonly token: object
  readonly images: ReadonlyMap<string, RecordedPdfImage>
  readonly pages: readonly string[]
  readonly fields: readonly string[]
}

export function recordingReferences(steps: readonly PdfSequenceStep[], pages: readonly string[], fields: readonly string[]) {
  const used = new Set<string>(), forms = new Set<string>()
  for (const { id, params } of steps) {
    if ('pageId' in params) used.add(params.pageId)
    if ('target' in params && params.target?.kind === 'page') used.add(params.target.pageId)
    if ('change' in params) {
      const change = params.change
      if (change.type === 'insert') {
        if (change.inheritFromPageId) used.add(change.inheritFromPageId)
      } else if ('pageIds' in change) change.pageIds.forEach(id => used.add(id))
      else used.add(change.pageId)
    }
    if ('fieldId' in params) forms.add(params.fieldId)
    if (id === 'pdf.command.clear-form-fields' || id === 'pdf.command.reset-form-fields') (params.fieldIds ?? fields).forEach(id => forms.add(id))
  }
  return { pages: pages.filter(id => used.has(id)), fields: fields.filter(id => forms.has(id)) }
}

function mappedIds(input: Readonly<Record<string, string>>, sources: readonly string[], targets: Set<string>) {
  if (!input || typeof input !== 'object' || Array.isArray(input)) throw new TypeError('录制映射格式无效。')
  const allowed = new Set(sources), result = new Map(Object.entries(input))
  for (const [from, to] of result) {
    if (!allowed.has(from) || !targets.delete(to)) throw new RangeError('录制映射不存在或重复。')
  }
  return result
}

/** Translate the private take before dispatch. Only objects created in this
 * take have an unambiguous counterpart in another document. */
export function mapPdfRecording(take: PdfRecordingTake, mapping: PdfRecordingMapping, target: readonly PdfPage[],
  widgets: readonly PdfFormField[], allocate: (prefix: string) => string) {
  assertPdfControlData(mapping, true)
  if (!mapping || Object.keys(mapping).some(key => !['pages', 'fields', 'order', 'edits'].includes(key))) throw new TypeError('录制映射格式无效。')
  const steps = editPdfRecording(take.steps, mapping.order ?? take.steps.map((_, i) => i), mapping.edits)
  const pages = mappedIds(mapping.pages, take.pages, new Set(target.map(page => page.id)))
  const fields = mappedIds(mapping.fields ?? {}, take.fields, new Set(widgets.filter(w => !w.password && !w.noExport && !w.readOnly).map(w => w.fieldId)))
  const objects = new Set<string>(), images = new Map<string, RecordedPdfImage>(), assets = new Map<string, string>()
  let plan = target, current = new Set(plan.map(p => p.id))
  function page(id: string) {
    const mapped = pages.get(id)
    if (!mapped || !current.has(mapped)) throw new RangeError('请为录制中的每个原始页指定有效目标页。')
    return mapped
  }
  function field(id: string) {
    const mapped = fields.get(id)
    if (!mapped) throw new RangeError('请为录制中的每个表单字段指定可编辑目标。')
    return mapped
  }
  function asset(id: string, kind: RecordedPdfImage['kind'], create = false) {
    const record = take.images.get(id)
    if (!record || record.kind !== kind) throw new RangeError('录制资源不可用。')
    let mapped = assets.get(id)
    if (!mapped && create) {
      mapped = allocate('office-image')
      assets.set(id, mapped)
      images.set(mapped, { ...record, asset: { ...record.asset, id: mapped } })
    }
    if (!mapped) throw new RangeError('请保留并前置图片插入步骤。')
    return mapped
  }
  const translated = steps.map((step): PdfSequenceStep => {
    const params = step.params
    const requireObject = (id: string) => {
      const key = pdfSequenceIdentity(step, id)
      if (!objects.has(key)) throw new RangeError('当前步骤引用了其他文档中的已有对象。')
      if (step.id.startsWith('pdf.command.remove-')) objects.delete(key)
    }
    if ('id' in params) requireObject(params.id)
    if ('objectId' in params) requireObject(params.objectId)
    if ('linkId' in params) requireObject(params.linkId)
    if ('input' in params && 'parentId' in params.input && params.input.parentId) requireObject(params.input.parentId)
    if ('patch' in params && 'parentId' in params.patch && params.patch.parentId) requireObject(params.patch.parentId)
    if (step.resultId && step.id !== 'pdf.command.change-pages') objects.add(pdfSequenceIdentity(step, step.resultId))
    if ('pageId' in params) params.pageId = page(params.pageId)
    if ('target' in params && params.target?.kind === 'page') params.target = { ...params.target, pageId: page(params.target.pageId) }
    if ('change' in params) {
      const change = params.change
      if (change.type === 'insert') {
        if (change.inheritFromPageId) change.inheritFromPageId = page(change.inheritFromPageId)
        const id = allocate('pdf-page')
        pages.set(change.id, id)
        change.id = id
      } else if ('pageIds' in change) change.pageIds = change.pageIds.map(page)
      else change.pageId = page(change.pageId)
      if (change.type !== 'apply' && change.type !== 'remove') {
        plan = changePdfPages(plan, change)
        current = new Set(plan.map(p => p.id))
        if (change.type === 'insert') return { id: 'pdf.command.change-pages', params: { change }, resultId: change.id }
      }
    }
    if (step.id === 'pdf.command.set-form-field-value') step.params.fieldId = field(step.params.fieldId)
    if (step.id === 'pdf.command.clear-form-fields' || step.id === 'pdf.command.reset-form-fields') {
      if ('actionId' in step.params && step.params.actionId) throw new RangeError('原始表单动作不能用于其他文件。')
      const fieldIds = (step.params.fieldIds ?? take.fields).map(field)
      if (!fieldIds.length) throw new RangeError('请指定表单字段。')
      step.params.fieldIds = fieldIds
    }
    if (step.id === 'pdf.command.crop-image') return { ...step, params: { ...step.params, assetId: asset(step.params.assetId, 'image') } }
    if (step.id === 'pdf.command.add-content-object' || step.id === 'pdf.command.update-content-object') {
      const input = 'input' in step.params ? step.params.input : step.params.patch
      if (input.image) input.image = { ...input.image, assetId: asset(input.image.assetId, 'image', 'input' in step.params) }
    }
    if (step.id === 'pdf.command.add-annotation' || step.id === 'pdf.command.update-annotation') {
      const input = 'input' in step.params ? step.params.input : step.params.patch
      if (input.stampImageAssetId) input.stampImageAssetId = asset(input.stampImageAssetId, 'stamp', 'input' in step.params)
    }
    return step
  })
  return { steps: translated, images }
}
