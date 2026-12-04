import type { FDocument } from './facade'
import { assertDocumentPublicRange } from './document-public-body'
import { documentBodyLocalOffset } from './document-body-types'
import { documentPublicRangeDeletePlan, normalizeDocumentPublicDeleteRange } from './document-public-delete'
import { collapsedSelection, documentBlockAncestry, documentId, runText, textTargets } from '../features/document/model/document-model'
import type { DocumentPublicTextInsertAddress } from '../features/document/services/document-public-text-mutation'

/** Fixed plain text normalizes CRLF/LF/CR to paragraph markers and gives every
 * new CR a new ID, retaining existing paragraph identities on the right. */
export function replacePublicDocumentText(document: FDocument, startOffset: number, endOffset: number, text: string, segmentId = ''): boolean {
  if (typeof text !== 'string') throw new TypeError('公开文档替换文本必须为字符串。')
  const index = document.getPublicBodyIndex(segmentId); assertDocumentPublicRange(index, startOffset, endOffset)
  const normalized = normalizeDocumentPublicDeleteRange(index, { startOffset, endOffset, segmentId })
  if (startOffset === endOffset) { normalized.startOffset = startOffset; normalized.endOffset = endOffset }
  const plan = documentPublicRangeDeletePlan(index, normalized.startOffset, normalized.endOffset), insertion: DocumentPublicTextInsertAddress = {}
  const position = index.positions.find(position => startOffset >= position.start && startOffset <= position.end)
  const target = position && textTargets(index.model).find(target => (target.cellBlockId ?? target.blockId) === position.block.id)
  if (position && target) insertion.point = { ...target, offset: documentBodyLocalOffset(position, startOffset, 'start') }
  else {
    const before = index.structures.blocks.filter(entry => entry.start === startOffset).sort((a, b) => b.end - a.end)[0]
    const after = [...index.structures.blocks].reverse().find(entry => entry.end === startOffset)
    if (before) insertion.beforeBlockId = before.block.id
    else if (after) insertion.afterBlockId = after.block.id
    else if (startOffset !== 0) throw new RangeError('公开文本范围起点没有真实内容容器。')
  }
  if ((insertion.beforeBlockId || insertion.afterBlockId) && plan.removeBlockIds.some(id =>
    (documentBlockAncestry(index.model, insertion.beforeBlockId ?? insertion.afterBlockId!) ?? []).some(block => block.id === id))) {
    const survives = (id: string) => !(documentBlockAncestry(index.model, id) ?? []).some(block => plan.removeBlockIds.includes(block.id))
    const next = index.positions.find(position => position.start >= startOffset && survives(position.block.id))
    const previous = [...index.positions].reverse().find(position => position.end <= startOffset && survives(position.block.id))
    const surviving = next ?? previous, point = surviving && textTargets(index.model).find(target => (target.cellBlockId ?? target.blockId) === surviving.block.id)
    delete insertion.beforeBlockId; delete insertion.afterBlockId
    if (surviving && point) insertion.point = { ...point, offset: next ? 0 : runText(surviving.block.runs).length }
  }
  const normalizedText = text.replace(/\r\n?/g, '\n'), fallback = target ?? textTargets(index.model)[0] ?? { blockId: index.model.blocks[0]?.id ?? document.id }
  const host = document.getSegmentHost(segmentId)
  if (startOffset === endOffset && !normalizedText) return false
  return document.executeCommand({ id: 'doc.command.replace-public-range', plan, insertion, text: normalizedText,
    paragraphIds: Array.from({ length: normalizedText.split('\n').length - 1 }, () => documentId('paragraph')),
    preserveInputSelection: true, ...(host ? { host } : {}) }, collapsedSelection({ ...fallback, offset: insertion.point?.offset ?? 0 })).changed
}
