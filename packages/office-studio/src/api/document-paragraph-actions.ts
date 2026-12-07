import type { FDocument } from './facade'
import { bodyRecord } from './document-body-style'
import { documentBodyNamedStyle } from './document-body-paragraph'
import { documentPublicParagraphs, type DocumentPublicBodyIndex } from './document-public-body'
import { collapsedSelection, findDocumentBlock, textTargets, type DocumentSelection } from '../features/document/model/document-model'
import type { DocumentParagraphInfo } from '../features/document/services/document-facade'
import type { DocumentParagraphInsertion } from '../features/document/services/document-paragraph-mutations'
import type { UniverDocumentParagraph } from './document-body-types'
import { cloneModel } from '../domain/serialization'

export interface DocumentParagraphFindOptions { matchCase?: boolean; occurrence?: number }
export interface DocumentParagraphFindQuery { text?: string; paragraphId?: string; blockId?: string; segmentId?: string }
export interface DocumentParagraphTextRange { startOffset: number; endOffset: number; segmentId: string }
export interface DocumentPublicParagraphInfo extends DocumentParagraphInfo { paragraph: UniverDocumentParagraph; paragraphIndex: number }

/** A paragraph handle is an ID, never a cached ordinal or text match. */
export function currentDocumentParagraph(index: DocumentPublicBodyIndex, paragraphId: string): DocumentPublicParagraphInfo {
  const matches = documentPublicParagraphs(index).filter(paragraph => paragraph.paragraphId === paragraphId)
  if (matches.length !== 1) throw new Error(matches.length ? `Document paragraph with id ${paragraphId} is duplicated` : `Document paragraph with id ${paragraphId} not found`)
  const paragraphIndex = index.data.body.paragraphs?.findIndex(paragraph => paragraph.paragraphId === paragraphId) ?? -1
  if (paragraphIndex < 0) throw new Error(`Document paragraph with id ${paragraphId} not found`)
  return { ...matches[0]!, paragraphIndex, paragraph: cloneModel(index.data.body.paragraphs![paragraphIndex]!) }
}

/** Fixed v1.6.0 uses literal Unicode regexp matches and public UTF-16 offsets. */
export function findDocumentParagraphTextRanges(info: Pick<DocumentParagraphInfo, 'text' | 'startOffset'>, text: string,
  segmentId = '', options: Pick<DocumentParagraphFindOptions, 'matchCase'> = {}): DocumentParagraphTextRange[] {
  if (typeof text !== 'string' || !text.length) throw new TypeError('Search text must be a non-empty string')
  if (options.matchCase !== undefined && typeof options.matchCase !== 'boolean') throw new TypeError('matchCase must be a boolean')
  const pattern = new RegExp(text.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), options.matchCase === false ? 'giu' : 'gu')
  return Array.from(info.text.matchAll(pattern), match => ({ startOffset: info.startOffset + match.index,
    endOffset: info.startOffset + match.index + match[0].length, segmentId }))
}

export function documentParagraphOccurrence(options: DocumentParagraphFindOptions = {}): number {
  const occurrence = options.occurrence ?? 0
  if (!Number.isSafeInteger(occurrence) || occurrence < 0) throw new RangeError('occurrence must be a non-negative integer')
  return occurrence
}

/** A direct bullet:null disables an inherited list. Exported direct bullets may
 * intentionally contain only listType, so list identity remains inherited. */
export function documentParagraphListState(index: DocumentPublicBodyIndex, paragraphId: string): { isListItem: boolean; isTask: boolean; checked: boolean } {
  currentDocumentParagraph(index, paragraphId)
  const paragraph = index.data.body.paragraphs?.find(paragraph => paragraph.paragraphId === paragraphId)
  if (!paragraph || paragraph.bullet === null) return { isListItem: false, isTask: false, checked: false }
  const styles = bodyRecord(index.model.metadata?.documentStyles) as Record<string, Record<string, unknown>>
  const inherited = documentBodyNamedStyle(paragraph.styleId ?? bodyRecord(index.model.metadata?.documentStyle).defaultParagraphStyleId, styles)
  const bullet = { ...bodyRecord(inherited.bullet), ...bodyRecord(paragraph.bullet) }
  const isListItem = !!Object.keys(bullet).length && bullet.listId !== '0'
  const isTask = isListItem && (bullet.listType === 'CHECK_LIST' || bullet.listType === 'CHECK_LIST_CHECKED')
  return { isListItem, isTask, checked: isTask && bullet.listType === 'CHECK_LIST_CHECKED' }
}

function paragraphSelection(document: FDocument, paragraphId: string, segmentId: string): DocumentSelection {
  const target = textTargets(document.getSegmentModel(segmentId)).find(target => (target.cellBlockId ?? target.blockId) === paragraphId)
  if (!target) throw new Error(`Document paragraph with id ${paragraphId} not found`)
  return collapsedSelection({ ...target, offset: 0 })
}

export function setDocumentParagraphTaskChecked(document: FDocument, paragraphId: string, checked: boolean, segmentId = ''): boolean {
  if (typeof checked !== 'boolean') throw new TypeError('checked must be a boolean')
  const state = documentParagraphListState(document.getPublicBodyIndex(segmentId), paragraphId)
  if (!state.isTask || state.checked === checked) return false
  const host = document.getSegmentHost(segmentId)
  return document.executeCommand({ id: 'doc.command.toggle-checklist-item', blockId: paragraphId, checked, preserveInputSelection: true, ...(host ? { host } : {}) },
    paragraphSelection(document, paragraphId, segmentId)).changed
}

/** The next paragraph's actual container is significant after BLOCK_END and in
 * cells; an insertion at public offset zero belongs to the root container. */
export function documentParagraphInsertion(index: DocumentPublicBodyIndex, ordinal: number): DocumentParagraphInsertion {
  if (!Number.isSafeInteger(ordinal)) throw new RangeError('Paragraph index must be an integer')
  const paragraphs = documentPublicParagraphs(index)
  if (ordinal <= 0) return { placement: 'start' }
  const next = paragraphs[ordinal], last = paragraphs.at(-1)
  return next ? { placement: 'before', paragraphId: next.paragraphId }
    : last ? { placement: 'after', paragraphId: last.paragraphId } : { placement: 'end' }
}

export function insertDocumentParagraph(document: FDocument, ordinal: number, text = '', segmentId = ''): DocumentParagraphInfo {
  if (typeof text !== 'string') throw new TypeError('Paragraph text must be a string')
  const index = document.getPublicBodyIndex(segmentId), insertion = documentParagraphInsertion(index, ordinal)
  const fallback = textTargets(index.model)[0] ?? { blockId: index.model.blocks[0]?.id ?? document.id }
  const selection = insertion.paragraphId ? paragraphSelection(document, insertion.paragraphId, segmentId) : collapsedSelection({ ...fallback, offset: 0 })
  const host = document.getSegmentHost(segmentId)
  const result = document.executeCommand({ id: 'doc.command.insert-paragraph', ...insertion, text, preserveInputSelection: true, ...(host ? { host } : {}) }, selection)
  if (!result.changed) throw new Error('Failed to insert paragraph.')
  const inserted = currentDocumentParagraph(document.getPublicBodyIndex(segmentId), result.selection.focus.cellBlockId ?? result.selection.focus.blockId)
  // The result caret is in the first inserted paragraph even for multiline input.
  return inserted
}

export function removeDocumentParagraph(document: FDocument, paragraphId: string, segmentId = ''): boolean {
  const index = document.getPublicBodyIndex(segmentId), info = currentDocumentParagraph(index, paragraphId)
  const host = document.getSegmentHost(segmentId), stream = index.data.body.dataStream
  const preserveTerminator = stream.endsWith('\r\n') && info.endOffset === stream.length - 2
  if (preserveTerminator && !info.text.length) return false
  if (!findDocumentBlock(index.model, paragraphId)) throw new Error(`Document paragraph with id ${paragraphId} not found`)
  return document.executeCommand({ id: 'doc.command.remove-paragraph', paragraphId, preserveTerminator, preserveInputSelection: true, ...(host ? { host } : {}) },
    paragraphSelection(document, paragraphId, segmentId)).changed
}
