import type { DocumentModel } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { equivalentModelData } from '../../../platform/commands/model-equivalence'

interface NoteInsertionProof { before: DocumentModel; after: DocumentModel }
const proofs = new WeakMap<DocumentModel, NoteInsertionProof>()

/** Only the actual note insertion planner seals this evidence. Persisted
 * metadata cannot grant the tracked-only protection exception. */
export function sealDocumentNoteInsertionProof(before: DocumentModel, after: DocumentModel): void {
  proofs.set(after, { before: cloneModel(before), after: cloneModel(after) })
}

export function transferDocumentNoteInsertionProof(source: DocumentModel, destination: DocumentModel): void {
  const proof = proofs.get(source)
  if (proof && source !== destination) { proofs.set(destination, proof); proofs.delete(source) }
}

export function consumeDocumentNoteInsertionProof(before: DocumentModel, after: DocumentModel): boolean {
  const proof = proofs.get(after); proofs.delete(after)
  if (!proof) return false
  const content = ({ metadata, ...model }: DocumentModel) => {
    const { documentRevisions: _revisions, ...remaining } = metadata ?? {}
    return { ...model, metadata: remaining }
  }
  return equivalentModelData(content(before), content(proof.before), ['modified', 'wordCount'])
    && equivalentModelData(content(after), content(proof.after), ['modified', 'wordCount'])
}
