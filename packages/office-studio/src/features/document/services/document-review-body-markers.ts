import { DocHostKind, DocRevisionKind } from '../../../domain/document-kinds'
import type { DocumentModel } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { documentId } from '../model/document-model'
import { documentBodyMarkerRecords, documentBodyMarkerRevisionAnchor, type DocumentBodyMarkerRevision } from '../model/document-body-marker-revisions'
import { documentNoteBodyMarkerCollection, setDocumentNoteBodyMarkers } from '../model/document-note-body-marker'
import { documentNoteReferenceOffsets } from '../model/document-note-boundary'
import { documentRevisionState, documentRevisionTargetBlock, documentRevisionTargets, noteDocumentRevisionTextEdit,
  reconcileDocumentRevisionsAfterEdit, setDocumentRevisionState, type DocumentTrackedRevision } from '../model/document-revisions'
import { rebaseDocumentRevisionsForEdit } from '../model/document-revisions'
import { applyDocumentBlockHostModel, documentModelForStoredBlockHost } from './document-block-host'

export function documentBodyMarkerRevisionAsAnchor(model: DocumentModel, change: DocumentBodyMarkerRevision): DocumentTrackedRevision {
  const anchor = documentBodyMarkerRevisionAnchor(model, change)
  return { id: change.id, kind: 'deletion', runs: [], author: change.author, blockId: anchor.blockId,
    startOffset: anchor.offset, endOffset: anchor.offset, startNoteReferenceCount: anchor.noteReferenceCount,
    endNoteReferenceCount: anchor.noteReferenceCount, startBodyMarkerCount: anchor.bodyMarkerCount, endBodyMarkerCount: anchor.bodyMarkerCount }
}

export function rebaseDocumentBodyMarkerReviewAnchors(model: DocumentModel, blockId: string,
  edit: Parameters<typeof rebaseDocumentRevisionsForEdit>[1]): void {
  const state = documentRevisionState(model)
  if (!state.bodyMarkers?.some(change => change.kind === DocRevisionKind.Deletion && change.anchor.blockId === blockId)) return
  const bodyMarkers = state.bodyMarkers.map(change => {
    if (change.kind !== DocRevisionKind.Deletion || change.anchor.blockId !== blockId) return change
    const point: DocumentTrackedRevision = { id: change.id, kind: 'deletion', runs: [], blockId, author: change.author,
      startOffset: change.anchor.offset, endOffset: change.anchor.offset,
      startNoteReferenceCount: change.anchor.noteReferenceCount, endNoteReferenceCount: change.anchor.noteReferenceCount,
      startBodyMarkerCount: change.anchor.bodyMarkerCount, endBodyMarkerCount: change.anchor.bodyMarkerCount }
    const next = rebaseDocumentRevisionsForEdit([point], edit)[0]!
    return { ...change, anchor: { blockId, offset: next.startOffset, noteReferenceCount: next.startNoteReferenceCount ?? 0, bodyMarkerCount: next.startBodyMarkerCount ?? 0 } }
  })
  setDocumentRevisionState(model, { ...state, bodyMarkers })
}

/** Derived markup restores deleted symbols and marks only those occurrences. */
export function projectDocumentBodyMarkerMarkup(model: DocumentModel): void {
  const state = documentRevisionState(model), changes = state.bodyMarkers ?? []
  const inserted = changes.filter(change => change.kind === DocRevisionKind.Insertion), deleted = changes.filter(change => change.kind === DocRevisionKind.Deletion)
  resolveDocumentBodyMarkerRevisions(model, new Set(deleted.map(change => change.id)), 'reject')
  const records = documentBodyMarkerRecords(model)
  for (const change of [...inserted, ...deleted]) {
    const marker = records.get(change.markerId)
    if (marker) marker.marker.source = { ...marker.marker.source, officeReviewMarkup: change.kind }
  }
}

/** Each symbol change reuses the same anchor journal as a text range mutation.
 * This keeps pending text and other deleted symbols on their original sides. */
export function resolveDocumentBodyMarkerRevisions(model: DocumentModel, ids: ReadonlySet<string>, decision: 'accept' | 'reject'): void {
  if (decision === 'accept') {
    const state = documentRevisionState(model)
    setDocumentRevisionState(model, { ...state, bodyMarkers: state.bodyMarkers?.filter(change => !ids.has(change.id)) }); return
  }
  // Reverse source order restores multiple removed marks at the same boundary
  // in their original order; insertion decisions use stable marker identities.
  for (const id of [...ids].reverse()) {
    const state = documentRevisionState(model), change = state.bodyMarkers?.find(change => change.id === id)
    if (!change) continue
    const anchor = documentBodyMarkerRevisionAnchor(model, change), target = documentRevisionTargets(model).get(anchor.blockId)
    const block = target && documentRevisionTargetBlock(model, target)
    if (!block || !target?.host || target.host.kind !== DocHostKind.Note) throw new RangeError('正文标记修订需要真实注释段落。')
    setDocumentRevisionState(model, { ...state, bodyMarkers: state.bodyMarkers?.filter(item => item.id !== id) })
    const before = cloneModel(model), collection = documentNoteBodyMarkerCollection(block) ?? { version: 1 as const, kind: change.noteKind, markers: [] }
    const markers = [...collection.markers], count = markers.length, deleting = change.kind === DocRevisionKind.Insertion
    if (deleting) markers.splice(anchor.bodyMarkerCount, 1)
    else markers.splice(anchor.bodyMarkerCount, 0, { id: change.markerId || documentId('note-body-marker'), offset: anchor.offset,
      noteReferenceCount: anchor.noteReferenceCount, source: cloneModel(change.source) })
    setDocumentNoteBodyMarkers(block, { ...collection, markers })
    delete block.metadata.html
    noteDocumentRevisionTextEdit(model, block.id, { start: anchor.offset, end: anchor.offset, text: '', beforeRuns: block.runs,
      trackableInsertion: false, sourceNoteRanks: { start: anchor.noteReferenceCount, end: anchor.noteReferenceCount },
      afterNoteReferences: documentNoteReferenceOffsets(block.runs), sourceBodyMarkerCounts: {
        start: anchor.bodyMarkerCount, end: anchor.bodyMarkerCount + Number(deleting),
      }, bodyMarkerTotals: { before: count, after: markers.length }, afterBodyMarkers: markers, bodyMarkerKind: collection.kind }, true)
    applyDocumentBlockHostModel(model, target.host, documentModelForStoredBlockHost(model, target.host), { stored: true })
    reconcileDocumentRevisionsAfterEdit(before, model, { userId: change.authorId ?? change.author, trackingOverride: false })
  }
}
