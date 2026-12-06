import type { DocumentModel, InlineRun } from '../domain/model'
import { record } from './validation'
import { equivalentModelData } from '../platform/commands/model-equivalence'
import { archiveDocumentNote, type DocumentNoteDeletionRevision } from '../features/document/model/document-note-deletions'
import { documentRevisionState, setDocumentRevisionState } from '../features/document/model/document-revisions'
import { documentNoteReferenceRecords } from '../features/document/notes/document-note-references'
import { documentNoteOwnedGraph } from '../features/document/model/document-note-revisions'
import { documentBookmarkMetadata, setDocumentBookmarks } from '../features/document/model/document-bookmark-anchors'
import { reconcileDocumentDrawingOwners } from '../features/document/shapes/document-drawing-state'
import { readOfficeEmbedResource, writeOfficeEmbedResource } from '../features/embedding/office-embed-model'

type ImportedDeletion = Omit<DocumentNoteDeletionRevision, 'archive'>
type PendingDeletion = { revision: ImportedDeletion; native: unknown }

export function importedDeletedNoteReference(raw: unknown, id: string, normalizeRun: (run: unknown, id: string) => InlineRun):
  Pick<ImportedDeletion, 'noteKind' | 'noteId' | 'reference'> | undefined {
  const value = record(raw), source = record(value.noteReference)
  const { kind, id: nativeId, customMark } = source
  if ((kind !== 'footnote' && kind !== 'endnote') || typeof nativeId !== 'number' || !Number.isSafeInteger(nativeId)
    || typeof source.sourceXml !== 'string' || typeof value.text !== 'string' || value.text.length > 4096
    || source.customMarkFollows !== (typeof customMark === 'string') || value.text !== (customMark ?? '')) return
  const noteId = String(nativeId)
  const reference = normalizeRun(value, 'removed-note-reference:' + id)
  reference.metadata = { ...reference.metadata, note: { type: kind, noteId } }
  reference.verticalAlign ??= 'superscript'
  return { noteKind: kind, noteId, reference }
}

/** An absent reference can own a retained definition only when the part, ID
 * and paragraph all match the checked native wrapper. Archive children first. */
export function applyImportedDeletedNotes(model: DocumentModel, pending: readonly PendingDeletion[]): PendingDeletion[] {
  if (!pending.length) return []
  const key = (kind: string, id: string) => JSON.stringify([kind, id])
  const linked = new Set(documentNoteReferenceRecords(model).map(ref => key(ref.kind, ref.note.id)))
  const counts = new Map<string, number>(), invalid = new Set<PendingDeletion>(), parents = new Map<string, PendingDeletion>()
  for (const entry of pending) {
    const { noteKind, noteId } = entry.revision, identity = key(noteKind, noteId)
    counts.set(identity, (counts.get(identity) ?? 0) + 1)
  }
  const byAnchorBlock = new Map<string, PendingDeletion[]>()
  for (const entry of pending) {
    const { noteKind, noteId, anchor, reference } = entry.revision, identity = key(noteKind, noteId)
    const note = (noteKind === 'footnote' ? model.footnotes : model.endnotes)?.[noteId], source = record(note?.metadata?.officeNoteSource)
    const mark = record(reference.metadata?.noteReference).customMark
    if (!note || source.nativeId !== Number(noteId) || source.noteType !== 'normal'
      || note.customMark !== undefined && note.customMark !== mark || linked.has(identity) || counts.get(identity) !== 1) {
      invalid.add(entry); continue
    }
    parents.set(identity, entry)
    const entries = byAnchorBlock.get(anchor.blockId) ?? []
    entries.push(entry); byAnchorBlock.set(anchor.blockId, entries)
  }
  const dependents = new Map<PendingDeletion, PendingDeletion[]>()
  for (const entry of parents.values()) {
    const { noteKind, noteId } = entry.revision
    const owned = documentNoteOwnedGraph(model, noteKind, noteId)
    dependents.set(entry, [...owned.blocks].flatMap(id => byAnchorBlock.get(id) ?? []))
  }
  const ordered: PendingDeletion[] = [], visiting = new Set<PendingDeletion>(), done = new Set<PendingDeletion>()
  const visit = (entry: PendingDeletion): boolean => {
    if (invalid.has(entry)) return false
    if (done.has(entry)) return true
    if (visiting.has(entry) || visiting.size >= 256) return false
    visiting.add(entry)
    const valid = (dependents.get(entry) ?? []).every(visit)
    visiting.delete(entry)
    if (valid) { ordered.push(entry); done.add(entry) }
    else invalid.add(entry)
    return valid
  }
  for (const entry of parents.values()) visit(entry)
  for (const { revision } of ordered) {
    const { noteKind, noteId, reference } = revision, state = documentRevisionState(model)
    const note = (noteKind === 'footnote' ? model.footnotes : model.endnotes)![noteId]!
    const mark = record(reference.metadata?.noteReference).customMark
    if (typeof mark === 'string') note.customMark = mark
    note.referenceBlockId = revision.anchor.blockId
    note.referenceRunId = reference.id
    const archive = archiveDocumentNote(model, noteKind, noteId, state), owned = new Set(archive.blockIds)
    for (const child of archive.notes) delete (child.kind === 'footnote' ? model.footnotes : model.endnotes)![child.note.id]
    if (archive.controls.length) model.contentControls = model.contentControls?.filter(control => !archive.controls.some(saved => saved.id === control.id))
    const drawingOwnerBase = { ...model }
    if (archive.shapes.length) model.shapes = model.shapes?.filter(shape => !archive.shapes.some(saved => saved.id === shape.id))
    if (archive.charts.length) model.charts = model.charts?.filter(chart => !archive.charts.some(saved => saved.id === chart.id))
    if (archive.drawings.length) reconcileDocumentDrawingOwners(drawingOwnerBase, model)
    if (archive.bookmarks.length) setDocumentBookmarks(model, documentBookmarkMetadata(model.metadata)
      .filter(bookmark => !archive.bookmarks.some(saved => equivalentModelData(saved, bookmark))))
    for (const saved of archive.comments) {
      if (!saved.remaining) delete model.comments![saved.comment.id]
      else {
        const anchor = saved.comment.anchor.filter(segment => !owned.has(segment.blockId))
        model.comments![saved.comment.id] = { ...saved.comment, anchor, referenceText: anchor.map(segment => segment.text).join('\n') }
      }
    }
    if (archive.embeds.length) {
      const resource = readOfficeEmbedResource(model)
      for (const embed of archive.embeds) resource.embeds[embed.embedId] = { ...embed, lifecycle: 'soft-deleted' }
      writeOfficeEmbedResource(model, resource)
    }
    const retained = new Set(Object.values(archive.revisions).flatMap(changes => (changes ?? []).map(change => change.id)))
    setDocumentRevisionState(model, { ...state, changes: state.changes.filter(change => !retained.has(change.id)),
      unresolved: state.unresolved.filter(change => !retained.has(change.id)),
      paragraphs: state.paragraphs?.filter(change => !retained.has(change.id)),
      paragraphFormats: state.paragraphFormats?.filter(change => !retained.has(change.id)),
      noteMoves: state.noteMoves?.filter(change => !retained.has(change.id)),
      notes: state.notes?.filter(change => !retained.has(change.id)), bodyMarkers: state.bodyMarkers?.filter(change => !retained.has(change.id)),
      noteDeletions: [...(state.noteDeletions ?? []).filter(change => !retained.has(change.id)), { ...revision, archive }] })
  }
  return [...invalid]
}
