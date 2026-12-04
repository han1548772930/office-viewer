import type { DocumentModel } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { documentId, blockAtPoint, runText, textTargets, type DocumentSelection } from '../model/document-model'
import type { DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import { documentRevisionState, rebaseDocumentRevisionsForFieldCaches, reconcileDocumentRevisionsAfterEdit,
  type DocumentRevisionFieldCacheEdit } from '../model/document-revisions'
import { documentTextFieldParagraphs, documentTextFieldRanges, documentTextFields, documentFieldLocked,
  insertDocumentTextFields, setDocumentTextFields, type DocumentTextFieldRange } from '../model/document-text-fields'
import { documentTextFieldTopologyParents } from '../model/document-text-field-topology'
import { assertDocumentPermission, permissionTargetsForSelection, permissionTargetsForChangedBlocks,
  type DocumentPermissionContext, type DocumentPermissionTarget } from '../permissions/document-permissions'
import { documentContentSearchHosts } from './document-content-search'
import { applyDocumentBlockHostModel, documentModelForBlockHost } from './document-block-host'
import { replaceSelectionText } from './document-text-replacement'
import { synchronizeDocumentContentControlsAfterEdit } from './content-control-editing'
import { synchronizeDocumentContentControlBindings } from './content-control-bindings'
import { documentMailMergeFieldInstruction, evaluateDocumentMailMergeField } from './document-mail-merge-fields'
import { normalizeDocumentMailMergeData, setDocumentMailMergeData, type DocumentMailMergeData } from './document-mail-merge-data'

const MERGE_FIELDS = new Set(['MERGEFIELD', 'MERGEREC', 'MERGESEQ', 'IF'])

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
    assertDocumentPermission(model.permissionRules ?? [], context, 'copy', targets)
    assertDocumentPermission(model.permissionRules ?? [], context, 'export', targets)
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

function revisionFieldParagraphs(model: DocumentModel, range: DocumentTextFieldRange): Array<{ blockId: string; offset: number; length: number }> {
  const first = range.startParagraph, last = range.endParagraph
  const paragraphs = first === last ? [first] : documentTextFieldParagraphs(model).filter(paragraph =>
    paragraph.absoluteStart >= first.absoluteStart && paragraph.absoluteStart <= last.absoluteStart)
  return paragraphs.map(paragraph => ({ blockId: paragraph.block.id, offset: paragraph.absoluteStart - first.absoluteStart, length: paragraph.text.length }))
}

/** Preview and output derive from a fresh detached template each time, so an
 * empty first recipient cannot erase later fields or accumulate range shifts. */
export function prepareDocumentMailMergeRecord(source: DocumentModel, dataInput: DocumentMailMergeData,
  options: DocumentMailMergeRecordOptions, context: DocumentPermissionContext): DocumentMailMergeOutput {
  return prepareNormalizedRecord(source, normalizeDocumentMailMergeData(dataInput), options, context)
}

function prepareNormalizedRecord(source: DocumentModel, data: DocumentMailMergeData,
  options: DocumentMailMergeRecordOptions, context: DocumentPermissionContext): DocumentMailMergeOutput {
  const index = options.recordIndex, sequence = options.sequence ?? index + 1
  if (!Number.isSafeInteger(index) || index < 0 || index >= data.records.length || !Number.isSafeInteger(sequence) || sequence < 1) throw new RangeError('邮件合并记录序号无效。')
  assertDocumentMailMergeReadable(source, context, options.keepFields !== true)
  const model = cloneModel(source), hosts = documentContentSearchHosts(model)
  const trackAnchors = documentRevisionState(model).changes.length > 0
  const revisionEdits: DocumentRevisionFieldCacheEdit[] = []
  let updatedFields = 0
  for (const host of hosts) {
    const scoped = host ? documentModelForBlockHost(model, host, true) : model
    const original = cloneModel(scoped), ranges = documentTextFieldRanges(scoped)
    const sourceParents = documentTextFieldTopologyParents(ranges)
    const ids = ranges.filter((range, index) => {
      if (!MERGE_FIELDS.has(range.field.field.toUpperCase())) return false
      // Updating a parent replaces its generated result, including the old
      // result's nested field definitions. Do not evaluate stale child caches.
      for (let parent = sourceParents[index]; parent !== undefined; parent = sourceParents[parent]) {
        if (MERGE_FIELDS.has(ranges[parent]!.field.field.toUpperCase())) return false
      }
      return true
    })
      .sort((left, right) => right.absoluteStart - left.absoluteStart || right.absoluteEnd - left.absoluteEnd).map(range => range.field.id)
    for (const id of ids) {
      const currentRanges = documentTextFieldRanges(scoped), range = currentRanges.find(range => range.field.id === id)
      if (!range) continue
      const sourceInfo = range.field.metadata?.source as Record<string, unknown> | undefined
      const topology = documentTextFieldTopologyParents(currentRanges), rangeIndex = currentRanges.indexOf(range)
      if (documentFieldLocked(range.field)) continue
      const parents: DocumentTextFieldRange[] = []
      for (let parent = topology[rangeIndex]; parent !== undefined; parent = topology[parent]) parents.push(currentRanges[parent]!)
      if (parents.some(parent => documentFieldLocked(parent.field))) continue
      const descendants = currentRanges.filter((_field, index) => {
        for (let parent = topology[index]; parent !== undefined; parent = topology[parent]) if (parent === rangeIndex) return true
        return false
      })
      if (descendants.some(child => documentFieldLocked(child.field))) continue
      if (sourceInfo?.nestedInInstruction || Array.isArray(sourceInfo?.nestedFields) && sourceInfo.nestedFields.length) throw new RangeError('合并字段仍含未转入编辑模型的嵌套定义：' + id)
      const selection = fieldSelection(scoped, range)
      assertDocumentPermission(source.permissionRules ?? [], context, 'edit', [...permissionTargetsForSelection(scoped, selection),
        { scope: 'entity', id }, ...[...parents, ...descendants].map(parent => ({ scope: 'entity' as const, id: parent.field.id }))])
      const evaluation = { data, recordIndex: index, sequence, locale: options.locale }
      const result = evaluateDocumentMailMergeField(range.field, evaluation)!
      const revisionSource = !host && trackAnchors ? revisionFieldParagraphs(scoped, range) : undefined
      const removed = new Set(descendants.map(child => child.field.id))
      for (const block of new Set(descendants.map(child => child.block))) setDocumentTextFields(block, documentTextFields(block).filter(field => !removed.has(field.id)))
      replaceSelectionText(scoped, selection, result, undefined, { preserveFieldId: id })
      const owner = documentTextFieldRanges(scoped).find(range => range.field.id === id)
      if (!owner) throw new RangeError('合并字段在更新时丢失：' + id)
      if (revisionSource) revisionEdits.push({ paragraphs: revisionSource, start: range.field.startOffset,
        end: range.absoluteEnd - range.startParagraph.absoluteStart, resultLength: owner.absoluteEnd - owner.absoluteStart,
        ...(owner.startParagraph !== owner.endParagraph ? { resultParagraphs: revisionFieldParagraphs(scoped, owner) } : {}) })
      setDocumentTextFields(owner.block, documentTextFields(owner.block).flatMap(field => field.id !== id ? [field]
        : options.keepFields === true ? [{ ...field, cachedResult: result }] : []))
      updatedFields++
    }
    if (ids.length) {
      synchronizeDocumentContentControlsAfterEdit(original, scoped, { origin: 'text-input' })
      if (host) applyDocumentBlockHostModel(model, host, scoped)
    }
  }
  rebaseDocumentRevisionsForFieldCaches(model, revisionEdits)
  const bindingBase = model.contentControls?.length && documentRevisionState(model).changes.length
    ? { ...model, blocks: cloneModel(model.blocks), metadata: { ...model.metadata } } : model
  const bindings = synchronizeDocumentContentControlBindings(source, model, { permissionContext: context })
  if (bindings.textEdits.length) reconcileDocumentRevisionsAfterEdit(bindingBase, model, { userId: context.userId, trackingOverride: false })
  assertDocumentPermission(source.permissionRules ?? [], context, 'edit', permissionTargetsForChangedBlocks(source, model))
  if (options.keepFields !== true) {
    setDocumentMailMergeData(model, undefined)
    delete model.metadata.documentMailMergeConnection
  }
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
  // Validate rows once and detach the source database once. Each materialized
  // recipient needs its template and selected row, not another copy of all rows.
  if (options.keepFields !== true) {
    setDocumentMailMergeData(template, undefined)
    delete template.metadata.documentMailMergeConnection
  }
  let bytes = 0
  for (const [sequence, recordIndex] of indices.entries()) {
    check()
    const result = prepareNormalizedRecord(template, data, { recordIndex, sequence: sequence + 1, locale: options.locale, keepFields: options.keepFields }, context)
    bytes += JSON.stringify(result.model).length * 2
    if (bytes > maximum) throw new RangeError('邮件合并输出超过内存预算，请缩小收件人范围。')
    output.push(result); options.onProgress?.(output.length, indices.length); check()
    if (sequence + 1 < indices.length) await new Promise<void>(resolve => setTimeout(resolve, 0))
  }
  check(); return output
}
