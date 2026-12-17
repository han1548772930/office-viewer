import { isDocumentNoteKind } from '../domain/document-kinds'
import type { DocumentBlock } from '../domain/model'
import { assertDocumentNoteReferenceBoundaryRank, documentNoteReferenceBoundaryRanks,
  documentNoteReferenceOffsets, type DocumentNoteReferenceOffset } from '../features/document/model/document-note-boundary'
import { parsedDocumentTextProjection } from './documentTextProjection'
import { record } from './validation'
import { documentNoteBodyMarkerCollection } from '../features/document/model/document-note-body-marker'

/** Duke's native revision collector retains childStart/childEnd before hiding
 * deleted runs. Verify those token boundaries against the literal paragraph;
 * the resulting reference rank survives empty labels and body-mark stripping. */
export function nativeDocumentRevisionBoundaries(block: DocumentBlock, revision: Record<string, unknown>,
  source: { start: number; end: number }, witness?: Record<string, unknown>): {
    startOffset: number; endOffset: number; startNoteReferenceCount: number; endNoteReferenceCount: number;
    startBodyMarkerCount?: number; endBodyMarkerCount?: number;
  } | undefined {
  const projection = parsedDocumentTextProjection(block)
  const details = record(record(block.metadata.source).details)
  const inlines = Array.isArray(details.inlines) ? details.inlines.map(record) : []
  const sourceNotes: DocumentNoteReferenceOffset[] = []
  const offsets = [0], ranks = [0]
  let literal = '', count = 0, complete = inlines.length > 0
  for (const [index, inline] of inlines.entries()) {
    if (inline.type !== 'text' && inline.type !== 'form_field' || typeof inline.text !== 'string') { complete = false; break }
    const startOffset = literal.length
    literal += inline.text
    const note = record(inline.noteReference)
    if (note.kind !== undefined) {
      if (!isDocumentNoteKind(note.kind)) { complete = false; break }
      sourceNotes.push({ runId: `source-${index}`, startOffset, endOffset: literal.length }); count++
    }
    offsets.push(literal.length); ranks.push(count)
  }
  complete &&= literal === projection.sourceText
  const currentNotes = documentNoteReferenceOffsets(block.runs)
  const markers = documentNoteBodyMarkerCollection(block)
  if (witness && (witness.id !== revision.id || witness.startOffset !== source.start || witness.endOffset !== source.end
    || witness.bodyMarkerTotal !== (markers?.markers.length ?? 0)
    || ['startNoteReferenceCount', 'endNoteReferenceCount', 'startBodyMarkerCount', 'endBodyMarkerCount', 'bodyMarkerTotal']
      .some(key => typeof witness[key] !== 'number' || !Number.isSafeInteger(witness[key]) || Number(witness[key]) < 0))) return undefined
  const rank = (offset: number, child: unknown): number | undefined => {
    if (complete && typeof child === 'number' && Number.isSafeInteger(child) && child >= 0
      && child < offsets.length && offsets[child] === offset) return ranks[child]
    if (!currentNotes.length) return 0
    if (child !== undefined) return undefined
    if (!complete) return undefined
    const bounds = documentNoteReferenceBoundaryRanks(sourceNotes, offset)
    return bounds.first === bounds.last ? bounds.first : undefined
  }
  try {
    const startRank = witness ? witness.startNoteReferenceCount as number : rank(source.start, revision.childStart)
    const endRank = witness ? witness.endNoteReferenceCount as number : rank(source.end, revision.childEnd)
    if (startRank === undefined || endRank === undefined) return undefined
    const startOffset = projection.mapBoundary(source.start, startRank), endOffset = projection.mapBoundary(source.end, endRank)
    if (startOffset === undefined || endOffset === undefined || startOffset > endOffset || startRank > endRank) return undefined
    const markerRank = (offset: number, rank: number, key: 'startBodyMarkerCount' | 'endBodyMarkerCount') => {
      const points = markers?.markers ?? []
      const first = points.filter(marker => marker.offset < offset || marker.offset === offset && marker.noteReferenceCount < rank).length
      const last = points.filter(marker => marker.offset < offset || marker.offset === offset && marker.noteReferenceCount <= rank).length
      const explicit = witness?.[key]
      if (explicit !== undefined) return Number(explicit) >= first && Number(explicit) <= last ? Number(explicit) : undefined
      return first === last ? first : undefined
    }
    const startBody = markerRank(startOffset, startRank, 'startBodyMarkerCount'), endBody = markerRank(endOffset, endRank, 'endBodyMarkerCount')
    if (startBody === undefined || endBody === undefined || startBody > endBody) return undefined
    return { startOffset, endOffset,
      startNoteReferenceCount: assertDocumentNoteReferenceBoundaryRank(currentNotes, startOffset, startRank),
      endNoteReferenceCount: assertDocumentNoteReferenceBoundaryRank(currentNotes, endOffset, endRank),
      ...(markers || witness ? { startBodyMarkerCount: startBody, endBodyMarkerCount: endBody } : {}) }
  } catch (error) { if (error instanceof RangeError) return undefined; throw error }
}
