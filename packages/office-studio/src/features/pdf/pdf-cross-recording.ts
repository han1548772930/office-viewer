import { assertPdfControlData } from './pdf-control-data.ts'
import { changePdfPages, type PdfPage } from './pdf-page-plan.ts'
import { editPdfRecording, pdfSequenceIdentity, type PdfSequenceStep, type RecordedPdfImage } from './pdf-command-sequence.ts'
import type { PdfRecordingParameter } from './pdf-recording-parameters.ts'
import { pdfFieldResetValue, validatePdfFieldValue, type PdfFormField, type PdfFormValue } from './pdf-form-model.ts'

export interface PdfRecordingMapping {
  readonly pages: Readonly<Record<string, string>>
  readonly fields?: Readonly<Record<string, string>>
  /** Keys are the opaque identifiers reported by PdfRecordingSource.objects. */
  readonly objects?: Readonly<Record<string, string>>
  readonly order?: readonly number[]
  readonly edits?: readonly PdfRecordingParameter[]
}

export interface PdfRecordingObject {
  readonly key: string
  readonly pageId: string
  readonly layer: 'content' | 'link' | 'annotation'
  readonly id: string
}

export interface PdfRecordingCandidate {
  readonly id: string
  readonly assetId?: string
}

export interface PdfRecordingSource {
  readonly unitId: string
  readonly name: string
  readonly revision: number
  readonly pages: readonly string[]
  readonly fields: readonly string[]
  readonly objects: readonly PdfRecordingObject[]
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
  const produced = new Set<string>(), external = new Map<string, PdfRecordingObject>()
  for (const step of steps) {
    const { id, params } = step
    if ('pageId' in params) {
      const reference = 'id' in params ? params.id : 'objectId' in params ? params.objectId : 'linkId' in params ? params.linkId
        : 'input' in params && 'parentId' in params.input ? params.input.parentId
        : 'patch' in params && 'parentId' in params.patch ? params.patch.parentId : undefined
      const track = (value: string) => {
        const key = pdfSequenceIdentity(step, value)
        if (produced.has(key) || external.has(key)) return
        const layer = 'layer' in params ? params.layer : id.endsWith('-link') ? 'link' : id.endsWith('-annotation') ? 'annotation' : 'content'
        external.set(key, Object.freeze({ key, layer, pageId: params.pageId, id: value }))
      }
      if (reference) track(reference)
      if ('patch' in params && 'parentId' in params.patch && params.patch.parentId) track(params.patch.parentId)
      if (step.resultId) produced.add(pdfSequenceIdentity(step, step.resultId))
    }
    if ('pageId' in params) used.add(params.pageId)
    if ('pageIds' in params) params.pageIds.forEach(id => used.add(id))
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
  return { pages: pages.filter(id => used.has(id)), fields: fields.filter(id => forms.has(id)), objects: Object.freeze([...external.values()]) }
}

function mappedIds(input: Readonly<Record<string, string>>, sources: readonly string[], targets: Set<string>) {
  if (!input || typeof input !== 'object' || Array.isArray(input)) throw new TypeError('录制映射格式无效。')
  const allowed = new Set(sources), result = new Map(Object.entries(input))
  for (const [from, to] of result) {
    if (!allowed.has(from) || !targets.delete(to)) throw new RangeError('录制映射不存在或重复。')
  }
  return result
}

/** Resolve all original identities before dispatch. New objects stay bound to their producers. */
export function mapPdfRecording(take: PdfRecordingTake, mapping: PdfRecordingMapping, target: readonly PdfPage[],
  widgets: readonly PdfFormField[], allocate: (prefix: string) => string,
  candidates: (pageId: string, layer: PdfRecordingObject['layer']) => readonly PdfRecordingCandidate[] = () => []) {
  assertPdfControlData(mapping, true)
  if (!mapping || Object.keys(mapping).some(key => !['pages', 'fields', 'objects', 'order', 'edits'].includes(key))) throw new TypeError('录制映射格式无效。')
  const steps = editPdfRecording(take.steps, mapping.order ?? take.steps.map((_, i) => i), mapping.edits)
  const pages = mappedIds(mapping.pages, take.pages, new Set(target.map(page => page.id)))
  const groups = new Map<string, PdfFormField[]>()
  for (const widget of widgets) {
    const group = groups.get(widget.fieldId)
    if (group) group.push(widget)
    else groups.set(widget.fieldId, [widget])
  }
  const writable = new Set<string>()
  for (const [id, group] of groups) {
    if (group.every(w => !w.password && !w.noExport) && group.some(w => !w.readOnly)) writable.add(id)
  }
  const fields = mappedIds(mapping.fields ?? {}, take.fields, writable)
  const pending = new Map<string, PdfFormValue>()
  const objects = new Set<string>(), images = new Map<string, RecordedPdfImage>(), assets = new Map<string, string>()
  const replacements = new Map<string, string>()
  const original = new Map<string, PdfRecordingCandidate>(), used = new Set<string>()
  const inputs = mapping.objects ?? {}
  if (typeof inputs !== 'object' || Array.isArray(inputs)) throw new TypeError('录制对象映射格式无效。')
  const references = recordingReferences(steps, take.pages, take.fields).objects
  const produced = new Set(steps.flatMap(step => step.resultId ? [pdfSequenceIdentity(step, step.resultId)] : []))
  if (Object.keys(inputs).length !== references.length) throw new RangeError('请为录制中的已有对象指定目标。')
  const inventory = new Map<string, Map<string, PdfRecordingCandidate>>()
  for (const ref of references) {
    const targetPage = pages.get(ref.pageId), id = inputs[ref.key]
    if (!targetPage || !id || typeof id !== 'string') throw new RangeError('录制目标页或对象不存在。')
    const scope = JSON.stringify([targetPage, ref.layer])
    let available = inventory.get(scope)
    if (!available) {
      available = new Map(candidates(targetPage, ref.layer).map(candidate => [candidate.id, candidate]))
      inventory.set(scope, available)
    }
    const item = available.get(id), key = JSON.stringify([targetPage, ref.layer, id])
    if (!item || used.has(key) || produced.has(JSON.stringify([ref.pageId, ref.layer, id]))) throw new RangeError('目标对象无效、重复或与新建对象冲突。')
    original.set(ref.key, item)
    used.add(key)
  }
  let plan = target, current = new Set(plan.map(p => p.id))
  function page(id: string) {
    const mapped = pages.get(id)
    if (!mapped || !current.has(mapped)) throw new RangeError('请为录制中的每个原始页指定有效目标页。')
    return mapped
  }
  function field(id: string) {
    const mapped = fields.get(id)
    if (!mapped) throw new RangeError('请为录制中的每个表单字段指定可编辑目标。')
    const group = groups.get(mapped)!.filter(widget => current.has(widget.pageId))
    if (!group.some(widget => !widget.readOnly)) throw new RangeError('保留的页面上没有可编辑的目标控件。')
    return { id: mapped, group }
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
    const sourceKey = 'id' in params ? pdfSequenceIdentity(step, params.id)
      : 'objectId' in params ? pdfSequenceIdentity(step, params.objectId) : undefined
    let cropAsset: string | undefined
    const requireObject = (id: string) => {
      const key = pdfSequenceIdentity(step, id)
      const existing = original.get(key)
      if (existing) {
        if (step.id.startsWith('pdf.command.remove-')) original.delete(key)
        if (step.id === 'pdf.command.crop-image') {
          if (!existing.assetId) throw new RangeError('图片裁剪需要目标图片。')
          cropAsset = existing.assetId
        }
        return existing.id
      }
      if (!objects.has(key)) throw new RangeError('当前步骤引用了其他文档中的已有对象。')
      if (step.id.startsWith('pdf.command.remove-')) objects.delete(key)
      return id
    }
    if ('id' in params) params.id = requireObject(params.id)
    if (step.id === 'pdf.command.crop-image') {
      const objectId = requireObject(step.params.objectId)
      return { ...step, params: { ...step.params, objectId, pageId: page(step.params.pageId),
        assetId: replacements.get(sourceKey!) ?? cropAsset ?? asset(step.params.assetId, 'image') } }
    }
    if ('linkId' in params) params.linkId = requireObject(params.linkId)
    if ('input' in params && 'parentId' in params.input && params.input.parentId) params.input = { ...params.input, parentId: requireObject(params.input.parentId) }
    if ('patch' in params && 'parentId' in params.patch && params.patch.parentId) params.patch = { ...params.patch, parentId: requireObject(params.patch.parentId) }
    if (step.resultId && step.id !== 'pdf.command.change-pages') objects.add(pdfSequenceIdentity(step, step.resultId))
    if ('pageId' in params) params.pageId = page(params.pageId)
    if ('pageIds' in params) params.pageIds = params.pageIds.map(page)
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
    if (step.id === 'pdf.command.set-form-field-value') {
      const { id, group } = field(step.params.fieldId)
      pending.set(id, validatePdfFieldValue(group, step.params.value, false, pending.get(id)))
      step.params.fieldId = id
    }
    if (step.id === 'pdf.command.clear-form-fields' || step.id === 'pdf.command.reset-form-fields') {
      if ('actionId' in step.params && step.params.actionId) throw new RangeError('原始表单动作不能用于其他文件。')
      const targets = (step.params.fieldIds ?? take.fields).map(field)
      if (!targets.length) throw new RangeError('请指定表单字段。')
      for (const { id, group } of targets) {
        const mode = step.id === 'pdf.command.clear-form-fields' ? 'empty' : 'default'
        pending.set(id, validatePdfFieldValue(group, pdfFieldResetValue(group[0]!, mode), true, pending.get(id)))
      }
      step.params.fieldIds = targets.map(target => target.id)
    }
    if (step.id === 'pdf.command.add-content-object' || step.id === 'pdf.command.update-content-object') {
      const input = 'input' in step.params ? step.params.input : step.params.patch
      if (step.id === 'pdf.command.update-content-object' && step.params.replacementAssetId !== undefined) {
        const source = step.params.replacementAssetId
        if (!input.image || source !== input.image.assetId || original.has(sourceKey!) && !original.get(sourceKey!)?.assetId) {
          throw new RangeError('替换图片需要有效的目标图片和录制资源。')
        }
        const mapped = asset(source, 'replacement', true)
        replacements.set(sourceKey!, mapped)
        step.params.replacementAssetId = mapped
        input.image = { ...input.image, assetId: mapped }
      } else if (input.image) {
        const kind = take.images.get(input.image.assetId)?.kind === 'replacement' ? 'replacement' : 'image'
        input.image = { ...input.image, assetId: asset(input.image.assetId, kind, 'input' in step.params && kind === 'image') }
      }
    }
    if (step.id === 'pdf.command.add-annotation' || step.id === 'pdf.command.update-annotation') {
      const input = 'input' in step.params ? step.params.input : step.params.patch
      if (input.stampImageAssetId) input.stampImageAssetId = asset(input.stampImageAssetId, 'stamp', 'input' in step.params)
    }
    return step
  })
  return { steps: translated, images }
}
