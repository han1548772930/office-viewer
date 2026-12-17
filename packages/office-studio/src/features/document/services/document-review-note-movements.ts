import { DocNoteKind } from '../../../domain/document-kinds'
import type { DocumentModel, DocumentNote } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { sameDocumentBlockHost, type DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import { documentNoteBodyMarkerBoundaryCount, documentNoteBodyMarkerCollection } from '../model/document-note-body-marker'
import { assertDocumentNoteReferenceBoundaryRank, documentNoteReferenceOffsets } from '../model/document-note-boundary'
import { assertDocumentNoteMovementIdentity, documentNoteMovementReference, type DocumentNoteMovementRevision } from '../model/document-note-movements'
import { documentNoteReferenceRunMatches } from '../model/document-note-reference'
import { runText } from '../model/document-model'
import { documentRevisionState, documentRevisionTargetBlock, documentRevisionTargets,
  reconcileDocumentRevisionsAfterEdit, rebaseDocumentRevisionsForEdit, setDocumentRevisionState, type DocumentTrackedRevision } from '../model/document-revisions'
import { isDocumentTextBoundary } from '../model/document-story'
import { relocateDocumentNoteReference } from '../notes/document-note-move'
import { documentNoteRevisionArchivedBlock, type DocumentNoteRevisionArchivedMovement } from '../model/document-note-revision-archives'
import { documentNoteDeletionAsAnchor, withRestoredDocumentNoteRevisionArchives } from './document-review-note-deletions'
import { documentModelForStoredBlockHost } from './document-block-host'

export function documentNoteMoveOrigin(model: DocumentModel, move: DocumentNoteMovementRevision): DocumentTrackedRevision {
  const { from } = move
  const archived = documentNoteRevisionArchivedBlock(model, from.blockId)
  const target = archived?.target ?? documentRevisionTargets(model).get(from.blockId)
  const block = archived?.block ?? (target && documentRevisionTargetBlock(model, target))
  if (!block || !sameDocumentBlockHost(move.host, target?.host) || !isDocumentTextBoundary(runText(block.runs), from.offset)) {
    throw new RangeError('注释移动的原位置已失效。')
  }
  assertDocumentNoteReferenceBoundaryRank(documentNoteReferenceOffsets(block.runs), from.offset, from.noteReferenceCount)
  documentNoteBodyMarkerBoundaryCount(documentNoteBodyMarkerCollection(block)?.markers ?? [], from.offset, from.noteReferenceCount, from.bodyMarkerCount, false)
  return { id: move.id, kind: 'deletion', runs: [], author: move.author, blockId: from.blockId, startOffset: from.offset, endOffset: from.offset,
    startNoteReferenceCount: from.noteReferenceCount, endNoteReferenceCount: from.noteReferenceCount,
    startBodyMarkerCount: from.bodyMarkerCount, endBodyMarkerCount: from.bodyMarkerCount }
}

export function documentNoteMoveNavigationOrigin(model: DocumentModel, move: DocumentNoteMovementRevision): DocumentTrackedRevision {
  const origin = documentNoteMoveOrigin(model, move)
  const archived = documentNoteRevisionArchivedBlock(model, move.from.blockId)
  if (!archived) return origin
  return { ...documentNoteDeletionAsAnchor(model, archived.root), id: move.id, author: move.author }
}

export function documentNoteMoveOriginInspectionModel(model: DocumentModel, move: DocumentNoteMovementRevision): DocumentModel {
  const archived = documentNoteRevisionArchivedBlock(model, move.from.blockId)
  if (!archived) return move.host ? documentModelForStoredBlockHost(model, move.host) : model
  const retained = { ...model, footnotes: { ...model.footnotes }, endnotes: { ...model.endnotes },
    contentControls: [...model.contentControls ?? [], ...archived.chain.flatMap(change => change.archive.controls)] }
  for (const change of archived.chain) for (const { kind, note } of change.archive.notes) retained[kind === DocNoteKind.Footnote ? 'footnotes' : 'endnotes'][note.id] = note
  return documentModelForStoredBlockHost(retained, archived.host)
}

/** A deleted destination is navigated through its outer live removal anchor.
 * The retained note, reference identity and source offsets still determine
 * the actual decision after its enclosing deletions have been restored. */
export function documentNoteMoveReviewDestination(model: DocumentModel, move: DocumentNoteMovementRevision,
  archived?: DocumentNoteRevisionArchivedMovement): { anchor: DocumentTrackedRevision; note: DocumentNote; host?: DocumentAuxiliaryBlockHost } {
  if (!archived) {
    const reference = documentNoteMovementReference(model, move)
    return { anchor: documentNoteMoveDestination(model, move), note: reference.note, host: reference.host }
  }
  assertDocumentNoteMovementIdentity(move)
  if (archived.move.id !== move.id) throw new RangeError('注释移动与目标删除归档身份不一致。')
  const deletion = archived.deletion, note = deletion.archive.notes.find(entry => entry.kind === move.noteKind && entry.note.id === move.noteId)?.note
  if (!note) throw new RangeError('归档移动目标没有保留其真实注释正文。')
  if (deletion.noteKind === move.noteKind && deletion.noteId === move.noteId) {
    if (move.blockId !== deletion.anchor.blockId || move.referenceRunId !== deletion.reference.id
      || !documentNoteReferenceRunMatches(deletion.reference, note, move.noteKind)) throw new RangeError('归档移动目标的真实删除引用不一致。')
  } else {
    const retained = { ...model, footnotes: { ...model.footnotes }, endnotes: { ...model.endnotes } }
    for (const change of archived.chain) for (const entry of change.archive.notes) retained[entry.kind === DocNoteKind.Footnote ? 'footnotes' : 'endnotes'][entry.note.id] = entry.note
    documentNoteMovementReference(retained, move)
  }
  return { anchor: { ...documentNoteDeletionAsAnchor(model, archived.root), id: move.id, author: move.author }, note, host: archived.root.host }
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
    withRestoredDocumentNoteRevisionArchives(model, [move.from.blockId], () => {
      const current = documentRevisionState(model), restored = current.noteMoves?.find(entry => entry.id === id)
      if (!restored) throw new RangeError('恢复删除归档后注释移动身份丢失。')
      documentNoteMovementReference(model, restored)
      documentNoteMoveOrigin(model, restored)
      setDocumentRevisionState(model, { ...current, noteMoves: current.noteMoves?.filter(entry => entry.id !== id) })
      const before = cloneModel(model)
      relocateDocumentNoteReference(model, restored.noteKind, restored.noteId, { ...restored.from, host: restored.host })
      reconcileDocumentRevisionsAfterEdit(before, model, { userId: restored.authorId ?? restored.author, trackingOverride: false })
    })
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
