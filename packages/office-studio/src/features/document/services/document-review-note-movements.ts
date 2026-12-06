import type { DocumentModel } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { sameDocumentBlockHost } from '../model/document-block-host'
import { documentNoteBodyMarkerBoundaryCount, documentNoteBodyMarkerCollection } from '../model/document-note-body-marker'
import { assertDocumentNoteReferenceBoundaryRank, documentNoteReferenceOffsets } from '../model/document-note-boundary'
import { documentNoteMovementReference, type DocumentNoteMovementRevision } from '../model/document-note-movements'
import { runText } from '../model/document-model'
import { documentRevisionState, documentRevisionTargetBlock, documentRevisionTargets,
  reconcileDocumentRevisionsAfterEdit, rebaseDocumentRevisionsForEdit, setDocumentRevisionState, type DocumentTrackedRevision } from '../model/document-revisions'
import { isDocumentTextBoundary } from '../model/document-story'
import { relocateDocumentNoteReference } from '../notes/document-note-move'

export function documentNoteMoveOrigin(model: DocumentModel, move: DocumentNoteMovementRevision): DocumentTrackedRevision {
  const { from } = move
  const target = documentRevisionTargets(model).get(from.blockId), block = target && documentRevisionTargetBlock(model, target)
  if (!block || !sameDocumentBlockHost(move.host, target?.host) || !isDocumentTextBoundary(runText(block.runs), from.offset)) {
    throw new RangeError('注释移动的原位置已失效。')
  }
  assertDocumentNoteReferenceBoundaryRank(documentNoteReferenceOffsets(block.runs), from.offset, from.noteReferenceCount)
  documentNoteBodyMarkerBoundaryCount(documentNoteBodyMarkerCollection(block)?.markers ?? [], from.offset, from.noteReferenceCount, from.bodyMarkerCount, false)
  return { id: move.id, kind: 'deletion', runs: [], author: move.author, blockId: from.blockId, startOffset: from.offset, endOffset: from.offset,
    startNoteReferenceCount: from.noteReferenceCount, endNoteReferenceCount: from.noteReferenceCount,
    startBodyMarkerCount: from.bodyMarkerCount, endBodyMarkerCount: from.bodyMarkerCount }
}

export function documentNoteMoveDestination(model: DocumentModel, move: DocumentNoteMovementRevision): DocumentTrackedRevision {
  const live = documentNoteMovementReference(model, move)
  const startOffset = live.offset, endOffset = live.offset + live.run.text.length
  const point = { id: move.id, author: move.author, blockId: move.blockId, startOffset, endOffset }
  return startOffset === endOffset ? { ...point, kind: 'deletion', runs: [] } : { ...point, kind: 'insertion' }
}

export function resolveDocumentNoteMovements(model: DocumentModel, ids: ReadonlySet<string>, decision: 'accept' | 'reject'): void {
  if (decision === 'accept') {
    const state = documentRevisionState(model)
    setDocumentRevisionState(model, { ...state, noteMoves: state.noteMoves?.filter(move => !ids.has(move.id)) }); return
  }
  for (const id of [...ids].reverse()) {
    const state = documentRevisionState(model), move = state.noteMoves?.find(entry => entry.id === id)
    if (!move) continue
    documentNoteMovementReference(model, move)
    documentNoteMoveOrigin(model, move)
    setDocumentRevisionState(model, { ...state, noteMoves: state.noteMoves?.filter(entry => entry.id !== id) })
    const before = cloneModel(model)
    relocateDocumentNoteReference(model, move.noteKind, move.noteId, { ...move.from, host: move.host })
    reconcileDocumentRevisionsAfterEdit(before, model, { userId: move.authorId ?? move.author, trackingOverride: false })
  }
}

export function rebaseDocumentNoteMoveReviewAnchors(model: DocumentModel, blockId: string,
  edit: Parameters<typeof rebaseDocumentRevisionsForEdit>[1]): void {
  const state = documentRevisionState(model)
  if (!state.noteMoves?.some(change => change.from.blockId === blockId)) return
  const noteMoves = state.noteMoves.map(move => {
    if (move.from.blockId !== blockId) return move
    const { from } = move
    const source: DocumentTrackedRevision = { id: move.id, kind: 'deletion', runs: [], author: move.author, blockId,
      startOffset: from.offset, endOffset: from.offset, startNoteReferenceCount: from.noteReferenceCount, endNoteReferenceCount: from.noteReferenceCount,
      startBodyMarkerCount: from.bodyMarkerCount, endBodyMarkerCount: from.bodyMarkerCount }
    const adjusted = rebaseDocumentRevisionsForEdit([source], edit)[0]!
    return { ...move, from: { blockId, offset: adjusted.startOffset, noteReferenceCount: adjusted.startNoteReferenceCount ?? 0,
      bodyMarkerCount: adjusted.startBodyMarkerCount ?? 0 } }
  })
  setDocumentRevisionState(model, { ...state, noteMoves })
}
