import type { DocumentModel } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { equivalentModelData } from '../../../platform/commands/model-equivalence'

type NoteReviewAction = 'insert' | 'delete' | 'move'
interface NoteReviewProof { before: DocumentModel; after: DocumentModel; action: NoteReviewAction }
const proofs = new WeakMap<DocumentModel, NoteReviewProof>()

/** Only the actual note planner seals this evidence. Persisted
 * metadata cannot grant the tracked-only protection exception. */
export function sealDocumentNoteReviewProof(before: DocumentModel, after: DocumentModel, action: NoteReviewAction): void {
  proofs.set(after, { before: cloneModel(before), after: cloneModel(after), action })
}

export function transferDocumentNoteReviewProof(source: DocumentModel, destination: DocumentModel): void {
  const proof = proofs.get(source)
  if (proof && source !== destination) { proofs.set(destination, proof); proofs.delete(source) }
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
