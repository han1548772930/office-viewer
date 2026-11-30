import type { DocumentModel } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { createParagraph, runText, sliceRuns, type DocumentSelection } from '../model/document-model'
import { documentTextFieldParagraphs, documentTextFieldRanges, transformDocumentTextFieldsForBlockRangeEdit } from '../model/document-text-fields'
import { transformContentControlsForBodyRangeEdit } from '../services/content-controls'
import { transformDocumentCommentAnchorsForBodyRangeEdit } from '../comments/document-comment-anchors'
import { documentNoteReferenceOffsets } from '../model/document-note-boundary'
import { documentTocIdAtBlock } from './document-toc'

/** Split the two shared author paragraphs on a detached candidate. Existing
 * field/bookmark/SDT/comment transforms retain both surrounding text regions. */
export function isolateDocumentTocResult(model: DocumentModel, tocId: string, selection?: DocumentSelection,
  timestamp = Date.now()): { model: DocumentModel; selection?: DocumentSelection } | undefined {
  const blocks = model.blocks.filter(block => documentTocIdAtBlock(block) === tocId)
  const source = documentTextFieldRanges(model).find(range => range.field.field.toUpperCase() === 'TOC'
    && blocks.some(block => block.id === range.block.id))
  if (!source || source.field.startOffset === 0 && source.field.endOffset === source.endParagraph.text.length) return undefined
  const candidate = cloneModel(model), fieldId = source.field.id
  let nextSelection = selection && cloneModel(selection)
  const split = (blockId: string, offset: number) => {
    const block = candidate.blocks.find(block => block.id === blockId)
    if (!block) throw new RangeError('原生目录的部分段落已不存在。')
    const before = documentTextFieldParagraphs(candidate), paragraph = before.find(value => value.block.id === blockId)!
    const tail = { ...cloneModel(block), id: createParagraph().id, runs: sliceRuns(block.runs, offset, runText(block.runs).length) }
    const head = sliceRuns(block.runs, 0, offset), references = [documentNoteReferenceOffsets(head), documentNoteReferenceOffsets(tail.runs)]
    delete tail.metadata.documentTextFields
    transformDocumentTextFieldsForBlockRangeEdit([block], offset, offset, '\n', [block, tail], undefined, candidate, references)
    block.runs = head; delete block.metadata.html; delete tail.metadata.html
    candidate.blocks.splice(candidate.blocks.indexOf(block) + 1, 0, tail)
    transformContentControlsForBodyRangeEdit(candidate, before, paragraph.absoluteStart + offset, paragraph.absoluteStart + offset, 1)
    transformDocumentCommentAnchorsForBodyRangeEdit(candidate, before, documentTextFieldParagraphs(candidate),
      paragraph.absoluteStart + offset, paragraph.absoluteStart + offset, '\n', timestamp)
    if (nextSelection) for (const key of ['anchor', 'focus'] as const) {
      const point = nextSelection[key]
      if (point.blockId === blockId && !point.cellBlockId && point.offset >= offset) nextSelection[key] = { ...point, blockId: tail.id, offset: point.offset - offset }
    }
  }
  if (source.field.startOffset > 0) split(source.block.id, source.field.startOffset)
  const current = documentTextFieldRanges(candidate).find(range => range.field.id === fieldId)!
  if (current.field.endOffset < current.endParagraph.text.length) split(current.endParagraph.block.id, current.field.endOffset)
  const range = documentTextFieldRanges(candidate).find(value => value.field.id === fieldId)!
  const first = candidate.blocks.indexOf(range.block), last = candidate.blocks.indexOf(range.endParagraph.block)
  for (const [index, block] of candidate.blocks.entries()) {
    if (index >= first && index <= last) continue
    if (documentTocIdAtBlock(block) === tocId) delete block.metadata.documentToc
  }
  return { model: candidate, ...(nextSelection ? { selection: nextSelection } : {}) }
}
