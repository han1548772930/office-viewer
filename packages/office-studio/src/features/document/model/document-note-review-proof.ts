import type { DocumentModel } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { equivalentModelData } from '../../../platform/commands/model-equivalence'

type NoteReviewAction = 'insert' | 'delete' | 'move'
interface NoteReviewProof { before: DocumentModel; after: DocumentModel; action: NoteReviewAction }
const proofs = new WeakMap<DocumentModel, NoteReviewProof>()
interface NoteInsertionCancellationProof { before: DocumentModel; after: DocumentModel; userId?: string; authors: string[] }
const cancellations = new WeakMap<DocumentModel, NoteInsertionCancellationProof>()

/** Only the actual note planner seals this evidence. Persisted
 * metadata cannot grant the tracked-only protection exception. */
export function sealDocumentNoteReviewProof(before: DocumentModel, after: DocumentModel, action: NoteReviewAction): void {
  proofs.set(after, { before: cloneModel(before), after: cloneModel(after), action })
}

export function transferDocumentNoteReviewProof(source: DocumentModel, destination: DocumentModel): void {
  const proof = proofs.get(source)
  if (proof && source !== destination) { proofs.set(destination, proof); proofs.delete(source) }
  const cancellation = cancellations.get(source)
  if (cancellation && source !== destination) { cancellations.set(destination, cancellation); cancellations.delete(source) }
}

/** The planner has completed one note-insertion cancellation, including its
 * actual movement dependencies and permission checks. Snapshot metadata alone
 * cannot authorize this exception to tracked-only protection. */
export function sealDocumentNoteInsertionCancellation(before: DocumentModel, after: DocumentModel,
  userId: string | undefined, authors: readonly string[]): void {
  cancellations.set(after, { before: cloneModel(before), after: cloneModel(after), userId, authors: [...authors] })
}

export function consumeDocumentNoteInsertionCancellation(before: DocumentModel, after: DocumentModel): { userId?: string; authors: string[] } | undefined {
  const proof = cancellations.get(after); cancellations.delete(after)
  if (!proof) return
  return equivalentModelData(before, proof.before, ['modified', 'wordCount'])
    && equivalentModelData(after, proof.after, ['modified', 'wordCount']) ? { userId: proof.userId, authors: proof.authors } : undefined
}

export function consumeDocumentNoteReviewProof(before: DocumentModel, after: DocumentModel): NoteReviewAction | undefined {
  const proof = proofs.get(after); proofs.delete(after)
  if (!proof) return
  const content = ({ metadata, ...model }: DocumentModel) => {
    const { documentRevisions: _revisions, ...remaining } = metadata ?? {}
    return { ...model, metadata: remaining }
  }
  return equivalentModelData(content(before), content(proof.before), ['modified', 'wordCount'])
    && equivalentModelData(content(after), content(proof.after), ['modified', 'wordCount'])
    ? proof.action : undefined
}
