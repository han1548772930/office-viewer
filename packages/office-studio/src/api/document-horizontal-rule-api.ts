import type { FDocument } from './facade'
import { documentParagraphBorderValue, type DocumentParagraphBorderValue } from '../features/document/model/document-horizontal-line'
import { collapsedSelection, documentId, textTargets } from '../features/document/model/document-model'
import { documentBodyLocalOffset } from './document-body-types'
import { assertDocumentPublicRange } from './document-public-body'
import type { DocumentParagraphInfo } from '../features/document/services/document-facade'
import type { DocumentHorizontalRuleInsert } from '../features/document/services/document-horizontal-rule-api'

/** Fixed public default uses pt for width/padding and inserts a single CR. */
export const DEFAULT_DOCUMENT_PUBLIC_RULE_BORDER: DocumentParagraphBorderValue = { padding: 5, color: { rgb: '#CDD0D8' }, width: 1, dashStyle: 1 }

export function insertPublicDocumentHorizontalRule(document: FDocument, offset: number, border: DocumentParagraphBorderValue = DEFAULT_DOCUMENT_PUBLIC_RULE_BORDER,
  segmentId = ''): DocumentParagraphInfo | null {
  documentParagraphBorderValue(border)
  if (!border) throw new TypeError('公开水平线需要段落边框。')
  const index = document.getPublicBodyIndex(segmentId); assertDocumentPublicRange(index, offset, offset)
  const paragraphId = documentId('paragraph'), host = document.getSegmentHost(segmentId)
  const position = index.positions.find(position => offset >= position.start && offset <= position.end)
  const target = position && textTargets(index.model).find(target => (target.cellBlockId ?? target.blockId) === position.block.id)
  const input: DocumentHorizontalRuleInsert = { paragraphId, border }
  if (position && target) input.at = { ...target, offset: documentBodyLocalOffset(position, offset) }
  else {
    const before = index.structures.blocks.filter(entry => entry.start === offset).sort((a, b) => b.end - a.end)[0]
    const after = [...index.structures.blocks].reverse().find(entry => entry.end === offset)
    if (before) input.beforeBlockId = before.block.id
    else if (after) input.afterBlockId = after.block.id
    else if (offset !== 0) throw new RangeError('水平线偏移没有对应的正文插入位置。')
  }
  const fallback = target ?? textTargets(index.model)[0] ?? { blockId: index.model.blocks[0]?.id ?? document.id }
  const result = document.executeCommand({ id: 'doc.command.insert-public-rule', ...input, preserveInputSelection: true, ...(host ? { host } : {}) },
    collapsedSelection({ ...fallback, offset: 0 }))
  if (!result.changed) return null
  return document.getParagraphInfos(segmentId).find(info => info.paragraphId === paragraphId) ?? null
}
