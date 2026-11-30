import type { DocumentBlock, DocumentModel } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { documentBookmarkMetadata, type DocumentBookmark, type DocumentBookmarkEndpoint } from '../model/document-bookmark-anchors'
import { documentEditingBlockHost, sameDocumentBlockHost } from '../model/document-block-host'
import { documentTextFieldParagraphs, documentTextFieldRanges, setDocumentTextFields, type DocumentTextField } from '../model/document-text-fields'
import { assertDocumentNoteReferenceBoundaryRank, documentNoteReferenceOffsets, remapDocumentNoteReferenceBoundary } from '../model/document-note-boundary'
import { compareDocumentNoteBoundaries } from '../model/document-note-boundary-edit'
import { documentFieldInstructionPacket, mapDocumentFieldInstructionPacket, withDocumentFieldInstructionPacket } from '../model/document-field-instruction-packet'

export interface DocumentClipboardTextSlice { source: DocumentBlock; copy: DocumentBlock; start: number; end: number; startNoteReferenceCount?: number; endNoteReferenceCount?: number }
const record = (value: unknown): value is Record<string, unknown> => !!value && typeof value === 'object' && !Array.isArray(value)

/** Cropping a clipboard selection adjusts local field/bookmark geometry without
 * changing the source. A partial field contributes its ordinary result text. */
export function projectDocumentClipboardTextRanges(model: DocumentModel, slices: readonly DocumentClipboardTextSlice[]): DocumentBookmark[] {
  const selected = new Map(slices.map(slice => [slice.source.id, slice])), paragraphs = documentTextFieldParagraphs(model)
  const contained = (startId: string, start: number, endId: string, end: number, startRank?: number, endRank?: number): boolean => {
    const from = selected.get(startId), to = selected.get(endId)
    const first = paragraphs.findIndex(paragraph => paragraph.block.id === startId), last = paragraphs.findIndex(paragraph => paragraph.block.id === endId)
    if (!from || !to || first < 0 || last < first || !paragraphs.slice(first, last + 1).every(paragraph => selected.has(paragraph.block.id))) return false
    const sourceStart = documentNoteReferenceOffsets(from.source.runs), sourceEnd = documentNoteReferenceOffsets(to.source.runs)
    const firstRank = assertDocumentNoteReferenceBoundaryRank(sourceStart, start, startRank), lastRank = assertDocumentNoteReferenceBoundaryRank(sourceEnd, end, endRank)
    return compareDocumentNoteBoundaries(from.start, assertDocumentNoteReferenceBoundaryRank(sourceStart, from.start, from.startNoteReferenceCount), start, firstRank) <= 0
      && compareDocumentNoteBoundaries(start, firstRank, from.end, assertDocumentNoteReferenceBoundaryRank(sourceStart, from.end, from.endNoteReferenceCount)) <= 0
      && compareDocumentNoteBoundaries(to.start, assertDocumentNoteReferenceBoundaryRank(sourceEnd, to.start, to.startNoteReferenceCount), end, lastRank) <= 0
      && compareDocumentNoteBoundaries(end, lastRank, to.end, assertDocumentNoteReferenceBoundaryRank(sourceEnd, to.end, to.endNoteReferenceCount)) <= 0
  }
  const boundary = (id: string, offset: number, rank?: number): DocumentBookmarkEndpoint => {
    const slice = selected.get(id)!, mapped = remapDocumentNoteReferenceBoundary(documentNoteReferenceOffsets(slice.source.runs),
      documentNoteReferenceOffsets(slice.copy.runs), offset, offset - slice.start, rank)
    return { blockId: slice.copy.id, offset: mapped.offset, ...(mapped.rank === undefined ? {} : { noteReferenceCount: mapped.rank }) }
  }
  const fields = documentTextFieldRanges(model).filter(range => contained(range.startParagraph.block.id, range.field.startOffset,
    range.endParagraph.block.id, range.field.endOffset, range.field.startNoteReferenceCount, range.field.endNoteReferenceCount)), fieldIds = new Set(fields.map(range => range.field.id))
  const byBlock = new Map<string, DocumentTextField[]>()
  for (const range of fields) {
    const from = boundary(range.startParagraph.block.id, range.field.startOffset, range.field.startNoteReferenceCount)
    const to = boundary(range.endParagraph.block.id, range.field.endOffset, range.field.endNoteReferenceCount)
    const field = cloneModel(range.field), source = field.metadata?.source
    if (record(source) && typeof source.parentFieldId === 'string' && !fieldIds.has(source.parentFieldId)) delete source.parentFieldId
    const packet = documentFieldInstructionPacket(field.metadata)
    if (packet) {
      const hasInstructionParagraphs = contained(packet.begin.blockId, packet.begin.offset, range.startParagraph.block.id, range.field.startOffset,
        packet.begin.noteReferenceCount, range.startNoteReferenceCount)
      const mapped = mapDocumentFieldInstructionPacket(packet, anchor => {
        const point = hasInstructionParagraphs ? boundary(anchor.blockId, anchor.offset, anchor.noteReferenceCount) : from
        const destination = hasInstructionParagraphs ? selected.get(anchor.blockId)!.copy : selected.get(range.startParagraph.block.id)!.copy
        return { ...point, noteReferenceCount: assertDocumentNoteReferenceBoundaryRank(documentNoteReferenceOffsets(destination.runs), point.offset, point.noteReferenceCount) }
      })
      field.metadata = withDocumentFieldInstructionPacket(field.metadata, mapped)
    }
    field.startOffset = from.offset; field.endOffset = to.offset
    field.startNoteReferenceCount = from.noteReferenceCount; field.endNoteReferenceCount = to.noteReferenceCount
    if (from.blockId === to.blockId) delete field.endBlockId
    else field.endBlockId = to.blockId
    const definitions = byBlock.get(from.blockId) ?? []
    definitions.push(field); byBlock.set(from.blockId, definitions)
  }
  for (const slice of slices) setDocumentTextFields(slice.copy, byBlock.get(slice.copy.id) ?? [])
  const host = documentEditingBlockHost(model)
  return documentBookmarkMetadata(model.metadata).flatMap(bookmark => {
    if (!sameDocumentBlockHost(bookmark.host, host) || !contained(bookmark.start.blockId, bookmark.start.offset, bookmark.end.blockId, bookmark.end.offset,
      bookmark.start.noteReferenceCount, bookmark.end.noteReferenceCount)) return []
    const from = boundary(bookmark.start.blockId, bookmark.start.offset, bookmark.start.noteReferenceCount)
    const to = boundary(bookmark.end.blockId, bookmark.end.offset, bookmark.end.noteReferenceCount)
    return [{ ...cloneModel(bookmark), host: undefined, start: from, end: to }]
  })
}
