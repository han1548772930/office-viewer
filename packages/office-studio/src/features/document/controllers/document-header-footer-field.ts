import type { DocumentModel } from '../../../domain/model'
import { documentBodyContentControls, encodeDocumentBodyWithPositions } from '../../../api/document-body-codec'
import { documentSegmentIdForHost } from '../../../api/document-segments'
import type { DocumentBodyParagraphPosition } from '../../../api/document-body-types'
import type { DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import { documentStoryDefaultStyle, isDocumentTextBoundary } from '../model/document-story'
import { runText, type DocumentPoint, type DocumentSelection } from '../model/document-model'
import { resolveDocumentBlockHost } from '../services/document-block-host'

export const DOCUMENT_INSERT_HEADER_FOOTER_FIELD = 'doc.command.insert-header-footer-field'
export interface DocumentHeaderFooterFieldInput {
  fieldType: 'PAGE' | 'NUMPAGES' | 'DATE' | 'TIME'
  selection?: { startOffset: number; endOffset: number; segmentId?: string; segmentPage?: number }
  segmentId?: string
  segmentPage?: number
  expectedDataStream?: string
  format?: 'short' | 'long' | 'time'
  automatic?: boolean
}

export function assertHeaderFooterFieldInput(input: Partial<DocumentHeaderFooterFieldInput>): asserts input is DocumentHeaderFooterFieldInput {
  const { fieldType, selection, segmentPage, segmentId, automatic, expectedDataStream, format } = input
  if (fieldType !== 'PAGE' && fieldType !== 'NUMPAGES' && fieldType !== 'DATE' && fieldType !== 'TIME'
    || segmentId !== undefined && (typeof segmentId !== 'string' || !segmentId.trim())
    || segmentPage !== undefined && (!Number.isSafeInteger(segmentPage) || segmentPage < -1)
    || expectedDataStream !== undefined && typeof expectedDataStream !== 'string'
    || automatic !== undefined && typeof automatic !== 'boolean'
    || format !== undefined && format !== 'short' && format !== 'long' && format !== 'time'
    || selection !== undefined && (!selection || typeof selection !== 'object' || Array.isArray(selection)
      || !Number.isSafeInteger(selection.startOffset) || selection.startOffset < 0
      || !Number.isSafeInteger(selection.endOffset) || selection.endOffset < selection.startOffset
      || selection.segmentId !== undefined && (typeof selection.segmentId !== 'string' || !selection.segmentId.trim())
      || selection.segmentPage !== undefined && (!Number.isSafeInteger(selection.segmentPage) || selection.segmentPage < -1))) {
    throw new TypeError('页眉页脚字段类型、格式或选区无效。')
  }
}

function boundary(positions: readonly DocumentBodyParagraphPosition[], point: DocumentPoint) {
  const position = positions.find(item => item.block.id === (point.cellBlockId ?? point.blockId))
  if (!position || !isDocumentTextBoundary(runText(position.block.runs), point.offset)) return undefined
  if (!position.spans.length) return point.offset === 0 ? position.start : undefined
  for (const span of position.spans) {
    if (point.offset < span.targetStart || point.offset > span.targetEnd) continue
    if (point.offset === span.targetStart) return span.sourceStart
    if (point.offset === span.targetEnd) return span.sourceEnd
    if (span.sourceEnd - span.sourceStart === span.targetEnd - span.targetStart) return span.sourceStart + point.offset - span.targetStart
  }
  return undefined
}

/** Validate the published stream against the live editing session before dispatching the normal story transaction. */
export function resolveHeaderFooterFieldAction(model: DocumentModel, host: Extract<DocumentAuxiliaryBlockHost, { kind: 'story' }>,
  page: number, active: DocumentSelection, input: DocumentHeaderFooterFieldInput) {
  assertHeaderFooterFieldInput(input)
  if (active.tableSelection || !Number.isSafeInteger(page) || page < 0) return undefined
  for (const requested of [input.segmentPage, input.selection?.segmentPage]) {
    if (requested !== undefined && Math.max(0, requested) !== page) return undefined
  }
  const view = resolveDocumentBlockHost(model, host)
  if (view.linked) return undefined
  if (input.segmentId !== undefined || input.selection?.segmentId !== undefined) {
    const currentId = documentSegmentIdForHost(model, host)
    if (input.segmentId !== undefined && input.segmentId !== currentId
      || input.selection?.segmentId !== undefined && input.selection.segmentId !== currentId) return undefined
  }
  const { data: { body }, positions } = encodeDocumentBodyWithPositions(view.content, documentStoryDefaultStyle(model),
    documentBodyContentControls(view.content, model.contentControls))
  if (input.expectedDataStream !== undefined && input.expectedDataStream !== body.dataStream) return undefined
  const a = boundary(positions, active.anchor), b = boundary(positions, active.focus)
  if (a === undefined || b === undefined) return undefined
  const start = Math.min(a, b), end = Math.max(a, b)
  if (end > body.dataStream.length - 2 || input.selection && (input.selection.startOffset !== start || input.selection.endOffset !== end)) return undefined
  if (body.customRanges?.some(range => {
    if (range.rangeType !== 1 || start > range.endIndex || end <= range.startIndex) return false
    const properties = range.properties
    const locked = properties && typeof properties === 'object' ? Reflect.get(properties, 'locked') : undefined
    return locked === 1 || locked === true
  })) return undefined
  if (input.fieldType === 'PAGE' || input.fieldType === 'NUMPAGES') return { action: 'insert-field' as const, field: input.fieldType }
  return { action: 'insert-date-time' as const, automatic: input.automatic !== false,
    format: input.format ?? (input.fieldType === 'TIME' ? 'time' as const : 'short' as const) }
}
