import { DocNoteKind, DocRevisionKind } from '../../../domain/document-kinds'
import type { DocumentModel, DocumentNote } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { assertDocumentNoteInsertionRevision, documentNoteRevisionBelongsTo, documentNoteRevisionDescendants, documentNoteRevisionReference, type DocumentNoteInsertionRevision } from '../model/document-note-revisions'
import { documentNoteRevisionArchivedMovements, documentNoteRevisionArchiveOwners, type DocumentNoteRevisionArchivedMovement, type DocumentNoteRevisionArchivedInsertion } from '../model/document-note-revision-archives'
import type { DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import { documentNoteReferenceRunMatches } from '../model/document-note-reference'
import type { DocumentNoteMovementRevision } from '../model/document-note-movements'
import { documentRevisionState, reconcileDocumentRevisionsAfterEdit, setDocumentRevisionState, type DocumentTrackedRevision } from '../model/document-revisions'
import { deleteDocumentNote } from '../notes/document-note-editing'
import { documentNoteDeletionAsAnchor, retireDocumentNoteMovementSources, withRestoredDocumentNoteRevisionArchives } from './document-review-note-deletions'
import { resolveDocumentNoteMovements } from './document-review-note-movements'

export interface DocumentNoteInsertionMovementDependency {
  move: DocumentNoteMovementRevision
  archived?: DocumentNoteRevisionArchivedMovement
  incoming: boolean
}

export function documentNoteInsertionReviewDestination(model: DocumentModel, change: DocumentNoteInsertionRevision,
  archived?: DocumentNoteRevisionArchivedInsertion): { anchor: DocumentTrackedRevision; note: DocumentNote; host?: DocumentAuxiliaryBlockHost } {
  assertDocumentNoteInsertionRevision(change)
  if (archived) {
    if (archived.insertion.id !== change.id) throw new RangeError('注释插入与目标删除归档身份不一致。')
    const deletion = archived.deletion, note = deletion.archive.notes.find(entry => entry.kind === change.noteKind && entry.note.id === change.noteId)?.note
    if (!note) throw new RangeError('归档插入没有保留其真实注释正文。')
    if (deletion.noteKind === change.noteKind && deletion.noteId === change.noteId) {
      if (change.blockId !== deletion.anchor.blockId || change.referenceRunId !== deletion.reference.id
        || !documentNoteReferenceRunMatches(deletion.reference, note, change.noteKind)) throw new RangeError('归档插入的真实删除引用不一致。')
    } else {
      const retained = { ...model, footnotes: { ...model.footnotes }, endnotes: { ...model.endnotes } }
      for (const owner of archived.chain) for (const entry of owner.archive.notes) retained[entry.kind === DocNoteKind.Footnote ? 'footnotes' : 'endnotes'][entry.note.id] = entry.note
      documentNoteRevisionReference(retained, change)
    }
    return { anchor: { ...documentNoteDeletionAsAnchor(model, archived.root), id: change.id, author: change.author }, note, host: archived.root.host }
  }
  const reference = documentNoteRevisionReference(model, change)
  const anchor = { id: change.id, author: change.author, blockId: reference.block.id, startOffset: reference.offset,
    endOffset: reference.offset + reference.run.text.length }
  return { anchor: reference.run.text ? { ...anchor, kind: 'insertion' } : { ...anchor, kind: 'deletion', runs: [] }, note: reference.note, host: reference.host }
}

/** Cancelling an inserted container cannot cancel a pre-existing note merely
 * because a later move placed its reference inside that container. */
export function documentNoteInsertionMovementDependencies(model: DocumentModel, change: DocumentNoteInsertionRevision): DocumentNoteInsertionMovementDependency[] {
  const graph = documentNoteRevisionDescendants(model, change), state = documentRevisionState(model)
  const retired = new Set(graph.blocks)
  for (const owner of documentNoteRevisionArchiveOwners(state.noteDeletions ?? [])) if (graph.blocks.has(owner.root.anchor.blockId)) {
    for (const id of owner.deletion.archive.blockIds) retired.add(id)
  }
  const result: DocumentNoteInsertionMovementDependency[] = []
  for (const move of state.noteMoves ?? []) {
    const source = retired.has(move.from.blockId), target = graph.blocks.has(move.blockId)
    if (source || target) result.push({ move, incoming: target && !source })
  }
  for (const archived of documentNoteRevisionArchivedMovements(model)) {
    const source = retired.has(archived.move.from.blockId), target = graph.blocks.has(archived.root.anchor.blockId)
    if (source || target) result.push({ move: archived.move, archived, incoming: target && !source })
  }
  return result
}

export function resolveDocumentNoteInsertions(model: DocumentModel, ids: ReadonlySet<string>, decision: 'accept' | 'reject'): void {
  let state = documentRevisionState(model)
  if (decision === 'accept') {
    setDocumentRevisionState(model, { ...state, notes: state.notes?.filter(change => !ids.has(change.id)) }); return
  }
  for (const id of ids) {
    state = documentRevisionState(model)
    const change = state.notes?.find(change => change.id === id)
    if (!change) continue // An already rejected parent owned this inserted descendant.
    for (const dependency of documentNoteInsertionMovementDependencies(model, change)) if (dependency.incoming) {
      const reject = () => resolveDocumentNoteMovements(model, new Set([dependency.move.id]), 'reject')
      if (dependency.archived) withRestoredDocumentNoteRevisionArchives(model, [dependency.move.from.blockId], reject, [dependency.move.id])
      else reject()
    }
    state = documentRevisionState(model)
    const descendants = documentNoteRevisionDescendants(model, change), retired = new Set(descendants.blocks)
    for (const owner of documentNoteRevisionArchiveOwners(state.noteDeletions ?? [])) if (descendants.blocks.has(owner.root.anchor.blockId)) {
      for (const blockId of owner.deletion.archive.blockIds) retired.add(blockId)
    }
    retireDocumentNoteMovementSources(model, retired)
    state = documentRevisionState(model)
    setDocumentRevisionState(model, { ...state,
      changes: state.changes.filter(change => !descendants.blocks.has(change.blockId)),
      paragraphFormats: state.paragraphFormats?.filter(change => !descendants.blocks.has(change.blockId)),
      paragraphs: state.paragraphs?.filter(change => !descendants.blocks.has(change.kind === DocRevisionKind.Insertion ? change.blockId : change.beforeBlockId)),
      bodyMarkers: state.bodyMarkers?.filter(change => !descendants.blocks.has(change.kind === DocRevisionKind.Insertion ? change.blockId : change.anchor.blockId)),
      noteDeletions: state.noteDeletions?.filter(change => !descendants.blocks.has(change.anchor.blockId)),
      noteMoves: state.noteMoves?.filter(change => !descendants.blocks.has(change.blockId)),
      notes: state.notes?.filter(change => !documentNoteRevisionBelongsTo(change, descendants.notes)),
      unresolved: state.unresolved.filter(change => !change.blockIds.length || !change.blockIds.every(id => descendants.blocks.has(id))) })
    const before = cloneModel(model)
    deleteDocumentNote(model, change.noteKind, change.noteId)
    reconcileDocumentRevisionsAfterEdit(before, model, { userId: change.authorId ?? change.author, trackingOverride: false })
  }
}
