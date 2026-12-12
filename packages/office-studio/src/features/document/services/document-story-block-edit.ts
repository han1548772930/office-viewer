import { documentFieldCacheState } from '../model/document-field-refresh'
import { createBlankDocument, type DocumentModel, type DocumentPageField, type DocumentStoryContent } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { readOfficeEmbeddedDocBlock } from '../../../domain/office-embedded-anchor'
import { blockAtPoint, collapsedSelection, documentId, sliceRuns, type DocumentSelection, type RunPatch } from '../model/document-model'
import { documentStoryDefaultStyle, documentStoryFieldDisplayRuns, documentStoryTextStyle, editDocumentStoryLocks,
  isDocumentTextBoundary, type DocumentStoryKey } from '../model/document-story'
import { documentStoryDisplayToInputOffset, documentStoryInputToDisplayOffset, documentStoryLiteralToDisplayOffset, projectDocumentStoryBlocks } from '../model/document-story-blocks'
import { documentFieldLocked, documentTextFieldParagraphs, documentTextFieldRanges, documentTextFields, setDocumentTextFields,
  type DocumentTextFieldRange } from '../model/document-text-fields'
import { documentFieldInstructionPacket, mapDocumentFieldInstructionPacket, withDocumentFieldInstructionPacket } from '../model/document-field-instruction-packet'
import { assertDocumentNoteReferenceBoundaryRank } from '../model/document-note-boundary'
import { documentPointAtClampedBodyOffset } from './document-block-insertion'
import { documentEmbeddedTextInsertionPoint } from './document-embedded-edits'
import { replaceSelectionText } from './document-text-replacement'
import { documentRunStyleAt, formatDocumentRunRange, validateDocumentRunPatch } from '../model/document-run-range'
import { assertDocumentPermission, permissionTargetsForSelection, type DocumentPermissionContext } from '../permissions/document-permissions'
import { assertDocumentTextSelectionEditable } from './document-text-formatting'
import { applyDocumentClearFormatting, clearDocumentFormattingRun, clearDocumentFormattingRuns, prepareDocumentClearFormatting } from './document-clear-formatting'
import { officeNumberingPrefixLength } from '../model/document-office-numbering-marker'
import { assertDocumentFontSizeDirection, documentFontSizePatch, type DocumentFontSizeDirection } from '../model/document-font-size'

/** A serializable transient plan. applySectionHeaderFooter consumes it before persistence. */
export interface DocumentStoryBlockEdit {
  expectedBlocks: string
  start: number
  end: number
  insert: string | Omit<DocumentPageField, 'story' | 'offset'>
  marks: RunPatch
  nativeFieldId?: string
}

export interface DocumentStoryBlockFormat {
  expectedBlocks: string
  start: number
  end: number
  patch: RunPatch
  clear?: boolean
  fontSizeDirection?: DocumentFontSizeDirection
}

export function documentStoryBlockSelection(content: DocumentStoryContent, start: number, end: number): DocumentSelection {
  const projection = projectDocumentStoryBlocks(content), model = { ...createBlankDocument(), blocks: content.blocks! }
  return rangeSelection(model, documentStoryInputToDisplayOffset(projection, start), documentStoryInputToDisplayOffset(projection, end))
}

/** Selected cached results and literal runs share native paragraph permissions and SDT locks. */
export function applyDocumentStoryBlockFormat(model: DocumentModel, content: DocumentStoryContent,
  request: DocumentStoryBlockFormat, context: DocumentPermissionContext): void {
  const buffer = inputText(content)
  if (!request || request.expectedBlocks !== JSON.stringify(content.blocks)
    || !isDocumentTextBoundary(buffer, request.start) || !isDocumentTextBoundary(buffer, request.end)
    || request.end < request.start || request.clear !== undefined && typeof request.clear !== 'boolean') throw new RangeError('页眉页脚格式来源或选区已变化。')
  validateDocumentRunPatch(request.patch)
  if (request.fontSizeDirection !== undefined) {
    assertDocumentFontSizeDirection(request.fontSizeDirection)
    if (request.clear || Object.keys(request.patch).length) throw new TypeError('字号增减不能同时清除或替换字符格式。')
  }
  const selection = documentStoryBlockSelection(content, request.start, request.end)
  assertDocumentPermission(model.permissionRules ?? [], context, 'edit', permissionTargetsForSelection(model, selection))
  assertDocumentTextSelectionEditable(model, selection)
  const projection = projectDocumentStoryBlocks(content), from = documentStoryInputToDisplayOffset(projection, request.start)
  const to = documentStoryInputToDisplayOffset(projection, request.end)
  if ((Object.hasOwn(request.patch, 'href') || Object.hasOwn(request.patch, 'metadata'))
    && projection.fields.some(range => range.absoluteStart >= from && range.absoluteStart < to || range.absoluteStart === from && from === to)) {
    throw new TypeError('页面字段对象不能接受链接或来源对象替换。')
  }
  if (request.clear) {
    for (const paragraph of documentTextFieldParagraphs(model)) if (from < paragraph.absoluteEnd && to > paragraph.absoluteStart
      && paragraph.block.metadata.contentLocked === true) throw new Error('选中的页眉页脚段落含已锁定内容。')
    const plan = prepareDocumentClearFormatting(model, selection, context)
    if (plan) {
      for (const target of [...plan.targets].reverse()) {
        const block = blockAtPoint(model, target), length = block?.metadata.officeNumberingMarker ? officeNumberingPrefixLength(block) ?? 0 : 0
        if (!block || !length) continue
        replaceSelectionText(model, { anchor: { ...target, offset: 0 }, focus: { ...target, offset: length } }, '')
        const adjust = (point: DocumentSelection['anchor']) => (point.cellBlockId ?? point.blockId) === block.id
          ? { ...point, offset: Math.max(0, point.offset - length) } : point
        plan.range = { ...plan.range, anchor: adjust(plan.range.anchor), focus: adjust(plan.range.focus) }
      }
      applyDocumentClearFormatting(model, plan.range, plan.targets, plan.defaults)
    }
  } else for (const paragraph of documentTextFieldParagraphs(model)) {
    const a = Math.max(0, from - paragraph.absoluteStart), b = Math.min(paragraph.text.length, to - paragraph.absoluteStart)
    if (b > a) {
      paragraph.block.runs = formatDocumentRunRange(paragraph.block.runs, a, b, request.fontSizeDirection === undefined
        ? request.patch : run => documentFontSizePatch(run.fontSize, request.fontSizeDirection!))
      delete paragraph.block.metadata.html
    }
  }
  // A zero-cache field is still a selected input object and keeps its author style.
  let removed = 0
  for (const range of projection.fields) {
    const position = range.absoluteStart - removed
    removed += range.absoluteEnd - range.absoluteStart - 1
    if ((!request.clear && range.absoluteStart !== range.absoluteEnd) || position < request.start || position >= request.end) continue
    const native = documentTextFieldRanges(model).find(candidate => candidate.field.id === range.field.id)!
    let style = { ...documentStoryDefaultStyle(model).text, ...request.patch }
    const cache = projectDocumentStoryBlocks({ ...content, blocks: model.blocks }).pageFields.find(field => fieldIdentity(field) === native.field.id)
    if (!cache) throw new RangeError('页眉页脚字段格式缺少原生缓存。')
    if (request.fontSizeDirection !== undefined) {
      const original = { ...style, ...cache.textStyle }
      style = { ...original, ...documentFontSizePatch(original.fontSize, request.fontSizeDirection) }
    }
    const displayed = documentStoryFieldDisplayRuns(cache, native.field.cachedResult ?? '', style)
    const runs = request.clear ? (native.field.cachedResult ?? '').length === 0
      ? displayed.map(run => clearDocumentFormattingRun(run, style))
      : clearDocumentFormattingRuns(displayed, 0, (native.field.cachedResult ?? '').length, style)
      : [{ ...style, id: documentId('field-format'), text: '' }]
    setDocumentTextFields(native.block, documentTextFields(native.block).map(field => field.id === native.field.id
      ? { ...field, metadata: { ...field.metadata, officeStoryStyleBaseline: style,
        ...(request.clear ? { officeStoryTextFormatCleared: true } : {}), officeStoryFieldCache: { version: 1, runs } } } : field))
  }
}

function fieldIdentity(field: DocumentPageField): string | undefined {
  const marker = field.metadata?.officeStoryBlockField
  return marker && typeof marker === 'object' && typeof Reflect.get(marker, 'fieldId') === 'string'
    ? Reflect.get(marker, 'fieldId') : undefined
}

function inputText(content: DocumentStoryContent): string {
  const projection = projectDocumentStoryBlocks(content)
  let value = projection.displayText
  for (const range of [...projection.fields].sort((a, b) => b.absoluteStart - a.absoluteStart || b.absoluteEnd - a.absoluteEnd)) {
    value = value.slice(0, range.absoluteStart) + '\uFFFC' + value.slice(range.absoluteEnd)
  }
  return value
}

function rangeSelection(model: DocumentModel, start: number, end: number): DocumentSelection {
  return { anchor: documentPointAtClampedBodyOffset(model, start), focus: documentPointAtClampedBodyOffset(model, end) }
}

/** A plain section setter edits literal text while retaining its separately authored page fields. */
export function applyDocumentStoryLiteralEdit(model: DocumentModel, content: DocumentStoryContent, story: DocumentStoryKey,
  start: number, end: number, text: string): void {
  const projection = projectDocumentStoryBlocks(content)
  const from = documentStoryLiteralToDisplayOffset(projection, start), to = documentStoryLiteralToDisplayOffset(projection, end)
  const segments: Array<{ start: number; end: number }> = []
  let cursor = from
  for (const field of projection.fields) {
    if (field.absoluteStart >= to) break
    if (field.absoluteEnd < from) continue
    if (field.absoluteStart > cursor) segments.push({ start: cursor, end: Math.min(to, field.absoluteStart) })
    cursor = Math.max(cursor, field.absoluteEnd)
  }
  if (cursor < to) segments.push({ start: cursor, end: to })
  const marks = documentRunStyleAt(content.runs, start, end)
  for (const segment of segments.slice(1).reverse()) replaceSelectionText(model, rangeSelection(model, segment.start, segment.end), '')
  const first = segments[0]
  if (first) {
    replaceSelectionText(model, rangeSelection(model, first.start, first.end), text, marks)
    return
  }
  const current = projectDocumentStoryBlocks({ ...content, blocks: model.blocks })
  let input = documentStoryDisplayToInputOffset(current, documentStoryLiteralToDisplayOffset(current, start))
  if (start !== end) {
    const preceding = new Set(projection.pageFields.filter(field => field.offset === start).map(fieldIdentity))
    let removed = 0
    for (const range of current.fields) {
      const position = range.absoluteStart - removed
      if (preceding.has(range.field.id)) input = position + 1
      removed += range.absoluteEnd - range.absoluteStart - 1
    }
  }
  applyDocumentStoryBlockEdit(model, current.content, story, { expectedBlocks: JSON.stringify(model.blocks),
    start: input, end: input, insert: text, marks: marks ?? {} })
}

/** Replays on a complete scoped model, so SDT/comment/bookmark sidecars use the same range mutation as Canvas input. */
export function applyDocumentStoryBlockEdit(model: DocumentModel, content: DocumentStoryContent, story: DocumentStoryKey,
  request: DocumentStoryBlockEdit): DocumentStoryContent {
  if (!request || typeof request !== 'object' || typeof request.expectedBlocks !== 'string' || request.expectedBlocks.length > 64 * 1024 * 1024
    || request.expectedBlocks !== JSON.stringify(content.blocks) || !Number.isSafeInteger(request.start) || !Number.isSafeInteger(request.end)
    || request.start < 0 || request.end < request.start || request.end > inputText(content).length) throw new RangeError('页眉页脚块编辑来源或选区已变化。')
  validateDocumentRunPatch(request.marks)
  const projection = projectDocumentStoryBlocks(content), buffer = inputText(content)
  const from = documentStoryInputToDisplayOffset(projection, request.start), to = documentStoryInputToDisplayOffset(projection, request.end)
  const text = (typeof request.insert === 'string' ? request.insert : request.insert.cachedResult ?? '').replace(/\r\n?/g, '\n')
  if (text.length * 2 > 32 * 1024 * 1024) throw new RangeError('页眉页脚输入超过单次文本预算。')
  const removed = new Set(projection.pageFields.filter(field => {
    const id = fieldIdentity(field), range = id && projection.fields.find(range => range.field.id === id)
    if (!range) return false
    let offset = range.absoluteStart
    for (const prior of projection.fields) {
      if (prior === range) break
      offset -= prior.absoluteEnd - prior.absoluteStart - 1
    }
    return offset >= request.start && offset < request.end
  }).map(fieldIdentity))
  for (const paragraph of documentTextFieldParagraphs(model)) {
    const fields = documentTextFields(paragraph.block)
    if (fields.some(field => removed.has(field.id))) setDocumentTextFields(paragraph.block, fields.filter(field => !removed.has(field.id)))
  }
  let selection = rangeSelection(model, from, to)
  if (request.start === request.end && (text || typeof request.insert !== 'string')
    && readOfficeEmbeddedDocBlock(blockAtPoint(model, selection.focus)?.metadata)) {
    selection = collapsedSelection(documentEmbeddedTextInsertionPoint(model, selection.focus))
  }
  const next = replaceSelectionText(model, selection, text, request.marks)
  if (typeof request.insert !== 'string') {
    const end = documentTextFieldParagraphs(model).find(paragraph => paragraph.block.id === (next.focus.cellBlockId ?? next.focus.blockId))!
    const finish = end.absoluteStart + next.focus.offset, begin = finish - text.length
    const first = documentTextFieldParagraphs(model).find(paragraph => begin >= paragraph.absoluteStart && begin <= paragraph.absoluteEnd)
    if (!first) throw new RangeError('页眉页脚字段缺少真实的起始段落。')
    let metadata = cloneModel(request.insert.metadata ?? {})
    delete metadata.officeStoryBlockField
    const packet = documentFieldInstructionPacket(metadata)
    if (packet) metadata = withDocumentFieldInstructionPacket(metadata, mapDocumentFieldInstructionPacket(packet,
      () => ({ blockId: first.block.id, offset: begin - first.absoluteStart,
        noteReferenceCount: assertDocumentNoteReferenceBoundaryRank(first.noteReferences, begin - first.absoluteStart) })))
    const id = request.nativeFieldId ?? documentId('story-field')
    if (documentTextFieldRanges(model).some(range => range.field.id === id)) throw new TypeError('页眉页脚原生字段身份重复。')
    setDocumentTextFields(first.block, [...documentTextFields(first.block), { id, field: request.insert.field,
      instruction: request.insert.instruction, cachedResult: text, startOffset: begin - first.absoluteStart,
      endOffset: next.focus.offset, ...(first.block.id === end.block.id ? {} : { endBlockId: end.block.id }),
      ...documentFieldCacheState(request.insert), locked: request.insert.locked, containsNestedFields: request.insert.containsNestedFields, metadata }])
    const range = documentTextFieldRanges(model).find(range => range.field.id === id)!
    applyFieldCacheRuns(model, range, { ...request.insert, story, cachedResult: text }, request.marks)
  }
  return projectDocumentStoryBlocks({ ...content, blocks: model.blocks,
    ...(content.locks ? { locks: editDocumentStoryLocks(content.locks, buffer, request.start, request.end,
      typeof request.insert === 'string' ? text.length : 1) } : {}) }).content
}

function applyFieldCacheRuns(model: DocumentModel, range: DocumentTextFieldRange, field: DocumentPageField, fallback: RunPatch = {}): void {
  const text = field.cachedResult ?? '', defaults = documentStoryDefaultStyle(model)
  const runs = documentStoryFieldDisplayRuns(field, text, documentStoryTextStyle(fallback, defaults.text))
    .map(run => ({ ...cloneModel(run), id: documentId('run') }))
  for (const paragraph of documentTextFieldParagraphs(model)) {
    const from = Math.max(range.absoluteStart, paragraph.absoluteStart), to = Math.min(range.absoluteEnd, paragraph.absoluteEnd)
    if (to <= from) continue
    paragraph.block.runs = [...sliceRuns(paragraph.block.runs, 0, from - paragraph.absoluteStart),
      ...sliceRuns(runs, from - range.absoluteStart, to - range.absoluteStart),
      ...sliceRuns(paragraph.block.runs, to - paragraph.absoluteStart)]
  }
}

/** pageFields is an adapter over native block fields once a story has blocks. */
export function applyDocumentStoryPageFields(model: DocumentModel, content: DocumentStoryContent, story: DocumentStoryKey,
  fields: readonly DocumentPageField[]): DocumentStoryContent {
  const original = projectDocumentStoryBlocks(content), used = new Set<string>()
  const requested = fields.filter(field => field.story === story).map(sourceField => {
    let field = sourceField
    const nativeId = fieldIdentity(field)
    const prior = nativeId ? original.pageFields.find(candidate => fieldIdentity(candidate) === nativeId)
      : original.pageFields.find(candidate => !used.has(fieldIdentity(candidate)!) && candidate.field === field.field
        && candidate.offset === field.offset && candidate.instruction === field.instruction)
    const id = prior && fieldIdentity(prior)
    if (nativeId && !prior || id && used.has(id)) throw new TypeError('页眉页脚字段来源重复或已失效。')
    if (id) used.add(id)
    if (prior && field.cachedResult !== prior.cachedResult && field.metadata?.officeStoryFieldCache !== undefined
      && JSON.stringify(field.metadata.officeStoryFieldCache) === JSON.stringify(prior.metadata?.officeStoryFieldCache)) {
      const runs = documentStoryFieldDisplayRuns({ ...field, cachedResult: prior.cachedResult }, field.cachedResult ?? '', documentStoryDefaultStyle(model).text)
      field = { ...field, metadata: { ...field.metadata, officeStoryFieldCache: { version: 1, runs } } }
    }
    return { field, prior, id }
  })
  const remove = (id: string) => {
    const range = documentTextFieldRanges(model).find(range => range.field.id === id)
    if (!range) throw new RangeError('页眉页脚原生字段已不存在。')
    if (documentFieldLocked(range.field)) throw new Error('已锁定的页眉页脚字段不能删除或移动。')
    setDocumentTextFields(range.block, documentTextFields(range.block).filter(field => field.id !== id))
    replaceSelectionText(model, rangeSelection(model, range.absoluteStart, range.absoluteEnd), '')
  }
  for (const range of [...original.fields].sort((a, b) => b.absoluteStart - a.absoluteStart)) {
    if (!used.has(range.field.id)) remove(range.field.id)
  }
  for (const entry of requested) {
    const { field, prior, id } = entry
    let current = projectDocumentStoryBlocks({ ...content, blocks: model.blocks }).content
    if (!id || field.offset !== prior?.offset) {
      if (id) remove(id)
      current = projectDocumentStoryBlocks({ ...content, blocks: model.blocks }).content
      const projection = projectDocumentStoryBlocks(current), offset = field.offset ?? projection.text.length
      const display = documentStoryLiteralToDisplayOffset(projection, offset)
      let input = display
      for (const range of projection.fields) if (range.absoluteEnd <= display) input -= range.absoluteEnd - range.absoluteStart - 1
      applyDocumentStoryBlockEdit(model, current, story, { expectedBlocks: JSON.stringify(model.blocks), start: input, end: input,
        insert: field, marks: field.textStyle ?? {}, ...(id ? { nativeFieldId: id } : {}) })
      continue
    }
    let range = documentTextFieldRanges(model).find(range => range.field.id === id)!
    const result = field.cachedResult ?? '', visible = projectDocumentStoryBlocks({ ...content, blocks: model.blocks }).displayText.slice(range.absoluteStart, range.absoluteEnd)
    if (documentFieldLocked(range.field) && result !== visible) throw new Error('已锁定的页眉页脚字段不能更新缓存。')
    if (result !== visible) {
      replaceSelectionText(model, rangeSelection(model, range.absoluteStart, range.absoluteEnd), result, field.textStyle,
        { preserveFieldId: id, cacheUpdate: true })
      range = documentTextFieldRanges(model).find(range => range.field.id === id)!
    }
    let metadata = cloneModel(field.metadata ?? range.field.metadata ?? {})
    delete metadata.officeStoryBlockField
    const packet = documentFieldInstructionPacket(range.field.metadata)
    if (packet) metadata = withDocumentFieldInstructionPacket(metadata, packet)
    setDocumentTextFields(range.block, documentTextFields(range.block).map(native => native.id === id
      ? { ...native, field: field.field, instruction: field.instruction, cachedResult: result, ...documentFieldCacheState(field), locked: field.locked,
        containsNestedFields: field.containsNestedFields, metadata } : native))
    range = documentTextFieldRanges(model).find(range => range.field.id === id)!
    applyFieldCacheRuns(model, range, { ...field, cachedResult: result })
  }
  return projectDocumentStoryBlocks({ ...content, blocks: model.blocks }).content
}
