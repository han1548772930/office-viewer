import { DOCUMENT_NOTE_KINDS, DocHostKind, DocNoteKind, DocRevisionKind } from '../../../domain/document-kinds'
import type { DocumentModel, DocumentNote, DocumentThreadComment } from '../../../domain/model'
import type { DocumentDrawingRef } from '../../../domain/document-shapes'
import type { OfficeEmbedDescriptor } from '../../../domain/office-embed'
import { cloneModel } from '../../../domain/serialization'
import { documentId, runText, type DocumentRun } from './document-model'
import { documentNoteOwnedGraph } from './document-note-revisions'
import type { DocumentRevisionState } from './document-revisions'
import type { DocumentBodyMarkerAnchor } from './document-body-marker-revisions'
import type { DocumentAuxiliaryBlockHost } from './document-block-host'
import { documentNoteReferenceOffsets, assertDocumentNoteReferenceBoundaryRank } from './document-note-boundary'
import { documentNoteBodyMarkerBoundaryCount, documentNoteBodyMarkerCollection } from './document-note-body-marker'
import { documentBookmarkMetadata, type DocumentBookmark } from './document-bookmark-anchors'
import { documentNoteReferenceRecords } from '../notes/document-note-references'
import { documentDrawingStateForHost } from '../shapes/document-drawing-state'
import { readOfficeEmbedResource } from '../../embedding/office-embed-model'
import { documentNotePermissionTargets } from '../permissions/document-note-permissions'
import type { DocumentPermissionTarget } from '../permissions/document-permissions'

export interface DocumentNoteDeletionArchive {
  notes: Array<{ kind: 'footnote' | 'endnote'; note: DocumentNote }>
  blockIds: string[]
  controls: NonNullable<DocumentModel['contentControls']>
  comments: Array<{ comment: DocumentThreadComment; anchors: Array<{ index: number; value: DocumentThreadComment['anchor'][number] }>; remaining: boolean }>
  bookmarks: DocumentBookmark[]
  shapes: NonNullable<DocumentModel['shapes']>
  charts: NonNullable<DocumentModel['charts']>
  drawings: Array<{ state: NonNullable<DocumentModel['drawingState']>; preceding?: DocumentDrawingRef }>
  embeds: OfficeEmbedDescriptor[]
  revisions: Omit<DocumentRevisionState, 'version' | 'tracking'>
  permissionTargets: DocumentPermissionTarget[]
}

/** Final content does not contain the deleted graph. Only its actual owned
 * resources are retained, so rejection cannot overwrite later document edits. */
export interface DocumentNoteDeletionRevision {
  id: string
  kind: 'deletion'
  noteKind: 'footnote' | 'endnote'
  noteId: string
  reference: DocumentRun
  anchor: DocumentBodyMarkerAnchor
  host?: DocumentAuxiliaryBlockHost
  author: string
  authorId?: string
  date?: string
  archive: DocumentNoteDeletionArchive
}

const key = (kind: string, id: string) => JSON.stringify([kind, id])
const refKey = (ref: DocumentDrawingRef) => `${ref.kind}:${ref.id}`

export function archiveDocumentNote(model: DocumentModel, noteKind: 'footnote' | 'endnote', noteId: string,
  state: DocumentRevisionState): DocumentNoteDeletionArchive {
  const owned = documentNoteOwnedGraph(model, noteKind, noteId)
  const belongs = (host?: DocumentAuxiliaryBlockHost) => host?.kind === DocHostKind.Note && owned.notes.has(key(host.noteKind, host.noteId))
  const notes: DocumentNoteDeletionArchive['notes'] = []
  const drawings: DocumentNoteDeletionArchive['drawings'] = []
  for (const kind of DOCUMENT_NOTE_KINDS) for (const note of Object.values(model[kind === DocNoteKind.Footnote ? 'footnotes' : 'endnotes'] ?? {})) {
    if (!owned.notes.has(key(kind, note.id))) continue
    notes.push({ kind, note })
    const graph = documentDrawingStateForHost(model, { kind: 'note', noteKind: kind, noteId: note.id })
    if (graph) {
      const roots = new Set(graph.rootOrder.map(refKey)), all = model.drawingState?.rootOrder ?? []
      const at = all.findIndex(ref => roots.has(refKey(ref)))
      drawings.push({ state: graph, ...(at > 0 ? { preceding: all[at - 1] } : {}) })
    }
  }
  const comments: DocumentNoteDeletionArchive['comments'] = []
  for (const comment of Object.values(model.comments ?? {})) {
    const anchors = comment.anchor.flatMap((value, index) => owned.blocks.has(value.blockId) ? [{ index, value }] : [])
    if (anchors.length) comments.push({ comment, anchors, remaining: anchors.length !== comment.anchor.length })
  }
  const result: DocumentNoteDeletionArchive = { notes, blockIds: [...owned.blocks],
    controls: (model.contentControls ?? []).filter(control => owned.blocks.has(control.blockRange?.blockIds[0] ?? control.tableRowRange?.tableId ?? control.blockId)),
    comments, bookmarks: documentBookmarkMetadata(model.metadata).filter(bookmark => belongs(bookmark.host)),
    shapes: (model.shapes ?? []).filter(shape => belongs(shape.placement.host)),
    charts: (model.charts ?? []).filter(chart => belongs(chart.placement.host)), drawings,
    embeds: Object.values(readOfficeEmbedResource(model).embeds).filter(embed => owned.blocks.has(embed.hostAnchorId)),
    revisions: {
      changes: state.changes.filter(change => owned.blocks.has(change.blockId)),
      paragraphFormats: state.paragraphFormats?.filter(change => owned.blocks.has(change.blockId)),
      paragraphs: state.paragraphs?.filter(change => owned.blocks.has(change.kind === DocRevisionKind.Insertion ? change.blockId : change.beforeBlockId)),
      notes: state.notes?.filter(change => owned.notes.has(key(change.noteKind, change.noteId))),
      noteDeletions: state.noteDeletions?.filter(change => owned.blocks.has(change.anchor.blockId)),
      // A removed target owns the moved entity and its pending history. A
      // source-only archive keeps the move in the live state at its target.
      noteMoves: state.noteMoves?.filter(change => owned.notes.has(key(change.noteKind, change.noteId)) || owned.blocks.has(change.blockId)),
      bodyMarkers: state.bodyMarkers?.filter(change => owned.blocks.has(change.kind === DocRevisionKind.Insertion ? change.blockId : change.anchor.blockId)),
      unresolved: state.unresolved.filter(change => change.blockIds.length > 0 && change.blockIds.every(id => owned.blocks.has(id))),
    }, permissionTargets: documentNotePermissionTargets(model, noteKind, noteId) }
  return cloneModel(result)
}

/** Capture only removed roots; a deleted parent owns all its removed children. */
export function captureDocumentNoteDeletions(before: DocumentModel, after: DocumentModel, state: DocumentRevisionState,
  tracking: boolean, actor: { userId: string; author?: string; date?: string }): DocumentNoteDeletionRevision[] {
  if (!tracking) return []
  const old = documentNoteReferenceRecords(before), current = new Set(documentNoteReferenceRecords(after).map(ref => key(ref.kind, ref.note.id)))
  const inserted = new Set((state.notes ?? []).map(change => key(change.noteKind, change.noteId)))
  const removed = new Set(old.filter(ref => !current.has(key(ref.kind, ref.note.id))).map(ref => key(ref.kind, ref.note.id)))
  const result: DocumentNoteDeletionRevision[] = []
  for (const reference of old) {
    const identity = key(reference.kind, reference.note.id)
    if (!removed.has(identity) || inserted.has(identity)
      || reference.host?.kind === DocHostKind.Note && removed.has(key(reference.host.noteKind, reference.host.noteId))) continue
    if (!reference.point || reference.linked) throw new RangeError('注释删除修订缺少可恢复的真实引用。')
    const archive = archiveDocumentNote(before, reference.kind, reference.note.id, state)
    for (const entry of archive.notes) if (after[entry.kind === DocNoteKind.Footnote ? 'footnotes' : 'endnotes']?.[entry.note.id]) {
      throw new RangeError('删除注释修订不能保留无引用正文或拆散其后代。')
    }
    const rank = documentNoteReferenceOffsets(reference.block.runs).findIndex(item => item.runId === reference.run.id)
    assertDocumentNoteReferenceBoundaryRank(documentNoteReferenceOffsets(reference.block.runs), reference.offset, rank)
    const body = documentNoteBodyMarkerBoundaryCount(documentNoteBodyMarkerCollection(reference.block)?.markers ?? [], reference.offset, rank, undefined, true)
    result.push({ id: documentId('revision'), kind: 'deletion', noteKind: reference.kind, noteId: reference.note.id,
      reference: cloneModel(reference.run), anchor: { blockId: reference.block.id, offset: reference.offset, noteReferenceCount: rank, bodyMarkerCount: body },
      ...(reference.host ? { host: cloneModel(reference.host) } : {}), author: actor.author || actor.userId, authorId: actor.userId,
      date: actor.date ?? new Date().toISOString(), archive })
  }
  return result
}

export function documentNoteDeletionText(change: DocumentNoteDeletionRevision): string {
  const root = change.archive.notes.find(entry => entry.kind === change.noteKind && entry.note.id === change.noteId)
  if (!root) throw new RangeError('删除注释修订缺少所属正文。')
  return root.note.content?.blocks ? root.note.text : root.note.content ? runText(root.note.content.runs) : root.note.text
}
