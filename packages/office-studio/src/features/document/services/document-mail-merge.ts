import type { DocumentModel } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { documentId, blockAtPoint, runText, textTargets, type DocumentSelection } from '../model/document-model'
import type { DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import { documentTextFieldRanges, documentTextFields, documentFieldLocked, documentTextFieldRangeContainsNested,
  insertDocumentTextFields, setDocumentTextFields, type DocumentTextFieldRange } from '../model/document-text-fields'
import { assertDocumentPermission, permissionTargetsForSelection, permissionTargetsForChangedBlocks,
  type DocumentPermissionContext, type DocumentPermissionTarget } from '../permissions/document-permissions'
import { documentContentSearchHosts } from './document-content-search'
import { applyDocumentBlockHostModel, documentModelForBlockHost } from './document-block-host'
import { replaceSelectionText } from './document-text-replacement'
import { synchronizeDocumentContentControlsAfterEdit } from './content-control-editing'
import { synchronizeDocumentContentControlBindings } from './content-control-bindings'
import { documentMailMergeFieldInstruction, evaluateDocumentMailMergeField } from './document-mail-merge-fields'
import { normalizeDocumentMailMergeData, setDocumentMailMergeData, type DocumentMailMergeData } from './document-mail-merge-data'

export interface DocumentMailMergeRecordOptions { recordIndex: number; sequence?: number; locale?: string; keepFields?: boolean }
export interface DocumentMailMergeOutput { model: DocumentModel; recordIndex: number; updatedFields: number }
export interface DocumentMailMergeGenerateOptions {
  recordIndices?: readonly number[]
  locale?: string
  keepFields?: boolean
  signal?: AbortSignal
  maxOutputBytes?: number
  assertCurrent?: () => void
  onProgress?: (completed: number, total: number) => void
}

/** Returning a complete document also returns all of its protected ranges.
 * Every configured scope participates, including source stories and entities. */
export function assertDocumentMailMergeReadable(model: DocumentModel, context: DocumentPermissionContext, output = false): void {
  const targets: DocumentPermissionTarget[] = (model.permissionRules ?? []).flatMap(rule => rule.scope !== 'document' && rule.targetId
    ? [{ scope: rule.scope, id: rule.targetId }] : [])
  assertDocumentPermission(model.permissionRules ?? [], context, 'view', targets)
  if (output) {
    assertDocumentPermission(model.permissionRules ?? [], context, 'copy')
    assertDocumentPermission(model.permissionRules ?? [], context, 'export')
  }
}

function fieldSelection(model: DocumentModel, range: DocumentTextFieldRange): DocumentSelection {
  const targets = textTargets(model), from = targets.find(target => (target.cellBlockId ?? target.blockId) === range.block.id),
    to = targets.find(target => (target.cellBlockId ?? target.blockId) === range.endParagraph.block.id)
  if (!from || !to) throw new RangeError('合并字段的段落已不存在。')
  return { anchor: { ...from, offset: range.field.startOffset }, focus: { ...to, offset: range.field.endOffset } }
}

export function insertDocumentMailMergeField(model: DocumentModel, selection: DocumentSelection, name: string,
  context: DocumentPermissionContext, host?: DocumentAuxiliaryBlockHost): { id: string; selection: DocumentSelection } {
  const draft = cloneModel(model), scoped = host ? documentModelForBlockHost(draft, host, true) : draft
  const instruction = documentMailMergeFieldInstruction(name), result = `«${name}»`, id = documentId('merge-field')
  assertDocumentPermission(model.permissionRules ?? [], context, 'edit', permissionTargetsForSelection(scoped, selection))
  const next = replaceSelectionText(scoped, selection, result), block = blockAtPoint(scoped, next.focus)!
  insertDocumentTextFields(block, [{ id, field: 'MERGEFIELD', instruction, cachedResult: result, startOffset: 0, endOffset: result.length }], next.focus.offset - result.length)
  if (host) applyDocumentBlockHostModel(draft, host, scoped)
  synchronizeDocumentContentControlsAfterEdit(model, draft, { origin: 'text-input' })
  synchronizeDocumentContentControlBindings(model, draft, { permissionContext: context })
  assertDocumentPermission(model.permissionRules ?? [], context, 'edit', permissionTargetsForChangedBlocks(model, draft))
  Object.assign(model, draft)
  return { id, selection: next }
}

/** Preview and output derive from a fresh detached template each time, so an
 * empty first recipient cannot erase later fields or accumulate range shifts. */
export function prepareDocumentMailMergeRecord(source: DocumentModel, dataInput: DocumentMailMergeData,
  options: DocumentMailMergeRecordOptions, context: DocumentPermissionContext): DocumentMailMergeOutput {
  const data = normalizeDocumentMailMergeData(dataInput), index = options.recordIndex, sequence = options.sequence ?? index + 1
  if (!Number.isSafeInteger(index) || index < 0 || index >= data.records.length || !Number.isSafeInteger(sequence) || sequence < 1) throw new RangeError('邮件合并记录序号无效。')
  assertDocumentMailMergeReadable(source, context, options.keepFields !== true)
  const model = cloneModel(source), hosts = documentContentSearchHosts(model)
  let updatedFields = 0
  for (const host of hosts) {
    const scoped = host ? documentModelForBlockHost(model, host, true) : model
    const original = cloneModel(scoped), ranges = documentTextFieldRanges(scoped)
    const ids = ranges.filter(range => ['MERGEFIELD', 'MERGEREC', 'MERGESEQ', 'IF'].includes(range.field.field.toUpperCase()))
      .sort((left, right) => right.absoluteStart - left.absoluteStart || right.absoluteEnd - left.absoluteEnd).map(range => range.field.id)
    for (const id of ids) {
      const currentRanges = documentTextFieldRanges(scoped), range = currentRanges.find(range => range.field.id === id)
      if (!range) continue
      const sourceInfo = range.field.metadata?.source as Record<string, unknown> | undefined
      if (sourceInfo?.nestedInInstruction || documentTextFieldRangeContainsNested(range, currentRanges)) throw new RangeError('原生嵌套字段需要先解析指令层级，不能用旧缓存代替邮件合并条件：' + id)
      if (documentFieldLocked(range.field)) continue
      const parents = currentRanges.filter(parent => parent.field.id !== id && parent.absoluteStart <= range.absoluteStart && parent.absoluteEnd >= range.absoluteEnd)
      if (parents.some(parent => documentFieldLocked(parent.field))) continue
      const selection = fieldSelection(scoped, range)
      assertDocumentPermission(source.permissionRules ?? [], context, 'edit', [...permissionTargetsForSelection(scoped, selection),
        { scope: 'entity', id }, ...parents.map(parent => ({ scope: 'entity' as const, id: parent.field.id }))])
      const result = evaluateDocumentMailMergeField(range.field, { data, recordIndex: index, sequence, locale: options.locale })!
      replaceSelectionText(scoped, selection, result, undefined, { preserveFieldId: id })
      const owner = documentTextFieldRanges(scoped).find(range => range.field.id === id)
      if (!owner) throw new RangeError('合并字段在更新时丢失：' + id)
      setDocumentTextFields(owner.block, documentTextFields(owner.block).flatMap(field => field.id !== id ? [field]
        : options.keepFields === true ? [{ ...field, cachedResult: result }] : []))
      updatedFields++
    }
    if (ids.length) {
      synchronizeDocumentContentControlsAfterEdit(original, scoped, { origin: 'text-input' })
      if (host) applyDocumentBlockHostModel(model, host, scoped)
    }
  }
  synchronizeDocumentContentControlBindings(source, model, { permissionContext: context })
  assertDocumentPermission(source.permissionRules ?? [], context, 'edit', permissionTargetsForChangedBlocks(source, model))
  if (options.keepFields !== true) setDocumentMailMergeData(model, undefined)
  model.id = documentId('mail-merge'); model.name = `${source.name || '文档'} ${index + 1}`; model.modified = true
  model.wordCount = textTargets(model).reduce((count, target) => count + runText(blockAtPoint(model, target)?.runs ?? []).replace(/\s/g, '').length, 0)
  return { model, recordIndex: index, updatedFields }
}

/** Generation yields between recipients and publishes only a complete result.
 * Large document layout/output remains on the existing Worker/WASM path. */
export async function generateDocumentMailMerge(source: DocumentModel, dataInput: DocumentMailMergeData,
  options: DocumentMailMergeGenerateOptions, context: DocumentPermissionContext): Promise<DocumentMailMergeOutput[]> {
  const data = normalizeDocumentMailMergeData(dataInput), indices = options.recordIndices === undefined ? data.records.map((_, index) => index) : [...options.recordIndices]
  const maximum = options.maxOutputBytes ?? 64 * 1024 * 1024
  if (!Number.isSafeInteger(maximum) || maximum < 1 || maximum > 512 * 1024 * 1024 || indices.length > 100_000
    || new Set(indices).size !== indices.length || indices.some(index => !Number.isSafeInteger(index) || index < 0 || index >= data.records.length)) throw new RangeError('邮件合并输出范围或内存预算无效。')
  const check = () => { options.signal?.throwIfAborted(); options.assertCurrent?.(); options.signal?.throwIfAborted() }
  check(); assertDocumentMailMergeReadable(source, context, true)
  const template = cloneModel(source), output: DocumentMailMergeOutput[] = []
  let bytes = 0
  for (const [sequence, recordIndex] of indices.entries()) {
    check()
    const result = prepareDocumentMailMergeRecord(template, data, { recordIndex, sequence: sequence + 1, locale: options.locale, keepFields: options.keepFields }, context)
    bytes += JSON.stringify(result.model).length * 2
    if (bytes > maximum) throw new RangeError('邮件合并输出超过内存预算，请缩小收件人范围。')
    output.push(result); options.onProgress?.(output.length, indices.length); check()
    if (sequence + 1 < indices.length) await new Promise<void>(resolve => setTimeout(resolve, 0))
  }
  check(); return output
}
