import { isDocumentNoteKind } from '../../../domain/document-kinds'
import type { DocumentModel } from '../../../domain/model'
import type { DocumentAuxiliaryBlockHost } from './document-block-host'
import { type DocumentBodyMarkerAnchor } from './document-body-marker-revisions'
import { documentRunHasNoteReference } from './document-note-reference'
import type { DocumentRun } from './document-model'
import { documentNoteReferenceRecords, type DocumentNoteReferenceRecord } from '../notes/document-note-references'
import type { DocumentNoteKind } from '../notes/document-note-types'

export interface DocumentNoteMoveDestination {
  blockId: string
  offset: number
  host?: DocumentAuxiliaryBlockHost
  noteReferenceCount?: number
  bodyMarkerCount?: number
}

export interface DocumentNoteMoveSource {
  noteKind: DocumentNoteKind
  noteId: string
  from: DocumentBodyMarkerAnchor
  reference: DocumentRun
  /** Original reference host; the destination is addressed by its live block/run. */
  host?: DocumentAuxiliaryBlockHost
}

/** The live note and its content remain authoritative at the destination. */
export interface DocumentNoteMovementRevision extends DocumentNoteMoveSource {
  id: string
  blockId: string
  referenceRunId: string
  author: string
  authorId?: string
  date?: string
}

const moves = new WeakMap<DocumentModel, DocumentNoteMoveSource>()

export function stageDocumentNoteMovement(candidate: DocumentModel, move: DocumentNoteMoveSource): void { moves.set(candidate, move) }

export function transferDocumentNoteMovement(source: DocumentModel, destination: DocumentModel): void {
  const move = moves.get(source)
  if (move && source !== destination) { moves.set(destination, move); moves.delete(source) }
}

export function takeDocumentNoteMovement(candidate: DocumentModel): DocumentNoteMoveSource | undefined {
  const move = moves.get(candidate)
  moves.delete(candidate)
  return move
}

export function assertDocumentNoteMovementIdentity(move: DocumentNoteMovementRevision): void {
  if (!isDocumentNoteKind(move.noteKind) || !move.id?.trim() || !move.referenceRunId?.trim() || !move.from?.blockId?.trim()
    || typeof move.author !== 'string' || move.author.length > 1024 || /[\u0000-\u001f\u007f]/u.test(move.author)
    || move.date !== undefined && (typeof move.date !== 'string' || move.date.length > 64 || /[\u0000-\u001f\u007f]/u.test(move.date))
    || !move.reference || !documentRunHasNoteReference(move.reference)) throw new TypeError('注释移动修订的身份或作者无效。')
}

export function documentNoteMovementReference(model: DocumentModel, move: DocumentNoteMovementRevision,
  references = documentNoteReferenceRecords(model)): DocumentNoteReferenceRecord {
  assertDocumentNoteMovementIdentity(move)
  const reference = references.find(entry => entry.kind === move.noteKind && entry.note.id === move.noteId)
  if (!reference?.point || reference.linked || reference.block.id !== move.blockId || reference.run.id !== move.referenceRunId) {
    throw new RangeError('注释移动修订失去了唯一的目标引用。')
  }
  return reference
}
