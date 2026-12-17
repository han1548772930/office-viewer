import { DocRevisionKind } from '../../../domain/document-kinds'
import type { DocumentModel } from '../../../domain/model'
import { equivalentModelData } from '../../../platform/commands/model-equivalence'
import { documentBlockHostId, documentEditingBlockHost, documentStoredBlockHosts, sameDocumentBlockHost } from './document-block-host'
import { documentId } from './document-model'
import { documentParagraphRevisionGroups, documentParagraphRevisionLayout, documentSupportsParagraphRevisions,
  projectDocumentParagraphRevisions, supportedRevisionParagraph, supportedRevisionParagraphSuccessor,
  type DocumentDeletedParagraphRevision, type DocumentParagraphRevision } from './document-paragraph-revisions'
import { documentRevisionParagraphBoundaries } from './document-revision-block-boundaries'
import { sortDocumentRevisions, type DocumentRevisionActor, type DocumentRevisionBoundaryEdit, type DocumentRevisionState,
  type DocumentTrackedRevision } from './document-revisions'

/** ONLYOFFICE tracks a removed paragraph mark independently of previously
 * revised runs. The boundary journal establishes which complete stored
 * paragraph was removed and which surviving paragraph owns its position. */
export function captureTrackedDocumentParagraphRemovals(before: DocumentModel, after: DocumentModel, state: DocumentRevisionState,
  boundaryEdits: readonly DocumentRevisionBoundaryEdit[], actor: DocumentRevisionActor, date: string): {
    paragraphs: readonly DocumentParagraphRevision[]; archived: ReadonlySet<string>; boundaryEdits: readonly DocumentRevisionBoundaryEdit[]
  } {
  const boundaries = new Map<string, Extract<DocumentRevisionBoundaryEdit, { kind: 'blocks' }>>(), touched = new Set<string>()
  for (const entry of boundaryEdits) {
    if (entry.kind === 'text') { touched.add(entry.blockId); continue }
    const { edit } = entry
    if (edit.kind === 'remove' && edit.before.length === 1 && edit.destination.offset === 0
      && !edit.destination.noteReferenceCount && !edit.destination.bodyMarkerCount && !boundaries.has(edit.before[0]!.id)) {
      boundaries.set(edit.before[0]!.id, entry)
    } else for (const block of [...edit.before, ...edit.after]) touched.add(block.id)
  }
  const pending = state.paragraphs ?? [], archived = new Set<string>()
  const unchanged = { paragraphs: pending, archived, boundaryEdits }
  if (!boundaries.size || !documentSupportsParagraphRevisions(before) || !documentSupportsParagraphRevisions(after)) return unchanged
  for (const change of state.paragraphFormats ?? []) touched.add(change.blockId)
  for (const record of state.unresolved) for (const id of record.blockIds) touched.add(id)
  for (const paragraph of pending) if (paragraph.kind === DocRevisionKind.Insertion) touched.add(paragraph.blockId)
  const priorMarkup = new Map(documentParagraphRevisionGroups(before, pending).map(group => [group.blocks, group.revisions]))
  const owners = (model: DocumentModel) => {
    const editing = documentEditingBlockHost(model)
    return [{ host: editing, blocks: model.blocks }, ...documentStoredBlockHosts(model).filter(group => !sameDocumentBlockHost(group.host, editing))]
      .map(({ host, blocks }) => [host ? documentBlockHostId(host) : 'body', blocks] as const)
  }
  const destinations = new Map(owners(after))
  const children = new Map<string, DocumentTrackedRevision[]>()
  for (const change of state.changes) if (boundaries.has(change.blockId)) {
    const changes = children.get(change.blockId) ?? []
    changes.push(change); children.set(change.blockId, changes)
  }
  const paragraphs: DocumentParagraphRevision[] = []
  for (const [host, original] of owners(before)) {
    const current = destinations.get(host), previous = priorMarkup.get(original) ?? []
    if (!current || original.length <= current.length) { paragraphs.push(...previous); continue }
    const live = new Set(current.map(block => block.id))
    const removed = new Map<string, DocumentDeletedParagraphRevision>()
    let successor: typeof original[number] | undefined
    for (let index = original.length - 1; index >= 0; index--) {
      const block = original[index]!
      if (live.has(block.id)) { successor = block; continue }
      const entry = boundaries.get(block.id), edit = entry?.edit
      if (edit?.kind !== 'remove' || !successor || edit.destination.blockId !== successor.id || touched.has(block.id)
        || !supportedRevisionParagraph(block) || !supportedRevisionParagraphSuccessor(successor)
        || !equivalentModelData(edit.before, documentRevisionParagraphBoundaries([block]))) continue
      const nested = children.get(block.id)
      removed.set(block.id, { id: documentId('revision'), kind: 'deletion', author: actor.author || actor.userId,
        authorId: actor.userId, date, block, beforeBlockId: successor.id,
        ...(nested?.length ? { children: sortDocumentRevisions(nested) } : {}) })
    }
    const remaining = original.filter(block => !removed.has(block.id))
    if (!removed.size || remaining.length !== current.length || remaining.some((block, index) => block.id !== current[index]?.id)) {
      paragraphs.push(...previous); continue
    }
    const rows = documentParagraphRevisionLayout(original, previous).map(row =>
      row.revision || !removed.has(row.block.id) ? row : { ...row, revision: removed.get(row.block.id)! })
    const projected = projectDocumentParagraphRevisions(rows, new Set(), 'accept')
    documentParagraphRevisionLayout(current, projected.revisions)
    for (const id of removed.keys()) archived.add(id)
    paragraphs.push(...projected.revisions)
  }
  if (!archived.size) return unchanged
  const archivedEntries = new Set<DocumentRevisionBoundaryEdit | undefined>([...archived].map(id => boundaries.get(id)))
  return { paragraphs, archived, boundaryEdits: boundaryEdits.filter(entry => !archivedEntries.has(entry)) }
}
