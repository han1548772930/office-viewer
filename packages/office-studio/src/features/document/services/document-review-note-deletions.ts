import { DocNoteKind, DocRevisionKind, isDocumentNoteKind } from '../../../domain/document-kinds'
import type { DocumentModel } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { equivalentModelData } from '../../../platform/commands/model-equivalence'
import { runText } from '../model/document-model'
import { sameDocumentBlockHost } from '../model/document-block-host'
import { documentBookmarkMetadata, setDocumentBookmarks } from '../model/document-bookmark-anchors'
import { documentNoteReferenceOffsets, assertDocumentNoteReferenceBoundaryRank } from '../model/document-note-boundary'
import { documentNoteBodyMarkerBoundaryCount, documentNoteBodyMarkerCollection } from '../model/document-note-body-marker'
import { documentNoteDeletionText, type DocumentNoteDeletionRevision } from '../model/document-note-deletions'
import { documentNoteRevisionArchivedBlock, documentNoteRevisionArchiveOwnerForRevision, documentNoteRevisionArchiveOwners } from '../model/document-note-revision-archives'
import type { DocumentNoteMovementRevision } from '../model/document-note-movements'
import type { DocumentNoteInsertionRevision } from '../model/document-note-revisions'
import { documentNoteOwnedGraph } from '../model/document-note-revisions'
import { documentRevisionState, documentRevisionTargets, documentRevisionTargetBlock, setDocumentRevisionState,
  reconcileDocumentRevisionsAfterEdit, rebaseDocumentRevisionsForEdit, type DocumentTrackedRevision } from '../model/document-revisions'
import { normalizeDocumentDrawingState } from '../shapes/document-drawing-state'
import { readOfficeEmbedResource, writeOfficeEmbedResource } from '../../embedding/office-embed-model'
import { renumberDocumentNotes } from '../notes/document-note-reference-sync'
import { documentNoteReferenceRecords } from '../notes/document-note-references'
import { deleteDocumentNote } from '../notes/document-note-editing'
import { documentModelForStoredBlockHost, applyDocumentBlockHostModel } from './document-block-host'
import { replaceSelectionText } from './document-text-replacement'
import { isDocumentTextBoundary } from '../model/document-story'
import { compareDocumentBodyMarkerAnchors } from '../model/document-body-marker-revisions'

export function documentNoteDeletionAsAnchor(model: DocumentModel, change: DocumentNoteDeletionRevision): DocumentTrackedRevision {
  if (change.kind !== DocRevisionKind.Deletion || !change.id || !isDocumentNoteKind(change.noteKind)) throw new TypeError('注释删除修订类型或身份无效。')
  documentNoteDeletionText(change)
  const target = documentRevisionTargets(model).get(change.anchor.blockId), block = target && documentRevisionTargetBlock(model, target)
  if (!block || !sameDocumentBlockHost(target?.host, change.host) || !isDocumentTextBoundary(runText(block.runs), change.anchor.offset)) {
    throw new RangeError('删除注释的恢复位置已失效。')
  }
  assertDocumentNoteReferenceBoundaryRank(documentNoteReferenceOffsets(block.runs), change.anchor.offset, change.anchor.noteReferenceCount)
  documentNoteBodyMarkerBoundaryCount(documentNoteBodyMarkerCollection(block)?.markers ?? [], change.anchor.offset,
    change.anchor.noteReferenceCount, change.anchor.bodyMarkerCount, false)
  return { id: change.id, kind: 'deletion', runs: [], author: change.author, blockId: change.anchor.blockId,
    startOffset: change.anchor.offset, endOffset: change.anchor.offset,
    startNoteReferenceCount: change.anchor.noteReferenceCount, endNoteReferenceCount: change.anchor.noteReferenceCount,
    startBodyMarkerCount: change.anchor.bodyMarkerCount, endBodyMarkerCount: change.anchor.bodyMarkerCount }
}

function appendUnique<T extends { id: string }>(current: readonly T[] | undefined, saved: readonly T[]): T[] {
  const ids = new Set((current ?? []).map(item => item.id))
  for (const item of saved) {
    if (ids.has(item.id)) throw new RangeError('恢复注释的资源身份已被使用：' + item.id)
    ids.add(item.id)
  }
  return [...current ?? [], ...cloneModel([...saved])]
}

function restoreResources(model: DocumentModel, change: DocumentNoteDeletionRevision): void {
  const archive = change.archive, live = documentRevisionTargets(model)
  if (archive.blockIds.some(id => live.has(id))) throw new RangeError('恢复注释的块身份已被其他正文使用。')
  for (const entry of archive.notes) {
    const property = entry.kind === DocNoteKind.Footnote ? 'footnotes' : 'endnotes'
    if (model[property]?.[entry.note.id]) throw new RangeError('恢复注释的身份已被使用。')
    model[property] = { ...model[property], [entry.note.id]: cloneModel(entry.note) }
  }
  if (archive.controls.length) model.contentControls = appendUnique(model.contentControls, archive.controls)
  if (archive.shapes.length) model.shapes = appendUnique(model.shapes, archive.shapes)
  if (archive.charts.length) model.charts = appendUnique(model.charts, archive.charts)
  for (const saved of archive.comments) {
    const current = model.comments?.[saved.comment.id]
    if (current && !saved.remaining) throw new RangeError('恢复注释的批注身份已被使用。')
    // A later explicit deletion of a surviving thread remains a deletion.
    if (!current && saved.remaining) continue
    const comment = cloneModel(current ?? saved.comment)
    if (current) {
      for (const { index, value } of saved.anchors) comment.anchor.splice(Math.min(index, comment.anchor.length), 0, cloneModel(value))
    }
    comment.referenceText = comment.anchor.map(segment => segment.text).join('\n')
    model.comments = { ...model.comments, [comment.id]: comment }
  }
  if (archive.bookmarks.length) {
    const savedIds = new Set(archive.bookmarks.map(item => item.id)), current = documentBookmarkMetadata(model.metadata)
    for (const item of current) if (savedIds.has(item.id) && !archive.bookmarks.some(saved => equivalentModelData(item, saved))) {
      throw new RangeError('恢复注释的书签身份已被改写。')
    }
    setDocumentBookmarks(model, [...current.filter(item => !savedIds.has(item.id)), ...cloneModel(archive.bookmarks)])
  }
  if (archive.drawings.length) {
    const state = cloneModel(model.drawingState ?? { version: 1 as const, revision: 0, groups: [], rootOrder: [] })
    const key = (ref: { kind: string; id: string }) => `${ref.kind}:${ref.id}`
    for (const saved of archive.drawings) {
      state.groups = appendUnique(state.groups, saved.state.groups)
      const roots = new Set(state.rootOrder.map(key))
      if (saved.state.rootOrder.some(ref => roots.has(key(ref)))) throw new RangeError('恢复注释的绘图顺序身份冲突。')
      const at = saved.preceding ? state.rootOrder.findIndex(ref => key(ref) === key(saved.preceding!)) + 1 : 0
      state.rootOrder.splice(at, 0, ...cloneModel(saved.state.rootOrder))
    }
    state.revision++; model.drawingState = normalizeDocumentDrawingState(state, model)
  }
  if (archive.embeds.length) {
    const resource = readOfficeEmbedResource(model)
    for (const saved of archive.embeds) {
      const current = resource.embeds[saved.embedId]
      if (!current || current.lifecycle !== 'soft-deleted'
        || !equivalentModelData(current, saved, ['lifecycle', 'updatedAt'])) throw new RangeError('恢复注释的嵌入关系已被独立改写。')
      resource.embeds[saved.embedId] = { ...current, lifecycle: saved.lifecycle, updatedAt: Date.now() }
    }
    writeOfficeEmbedResource(model, resource)
  }
}

export function resolveDocumentNoteDeletions(model: DocumentModel, ids: ReadonlySet<string>, decision: 'accept' | 'reject'): void {
  if (decision === 'accept') {
    const state = documentRevisionState(model)
    const removed = (state.noteDeletions ?? []).filter(change => ids.has(change.id))
    const retiredBlocks = new Set(documentNoteRevisionArchiveOwners(removed).flatMap(owner => owner.deletion.archive.blockIds))
    // The accepted source no longer belongs to the original document. Its
    // still-pending target becomes an ordinary note insertion with the same
    // review identity, author and destination, which can itself be rejected.
    setDocumentRevisionState(model, { ...state, noteDeletions: state.noteDeletions?.filter(change => !ids.has(change.id)) })
    retireDocumentNoteMovementSources(model, retiredBlocks); return
  }
  for (const id of [...ids].reverse()) {
    const state = documentRevisionState(model), change = state.noteDeletions?.find(item => item.id === id)
    if (!change) continue
    const afterThis = state.noteDeletions!.slice(state.noteDeletions!.indexOf(change) + 1)
    const trailing = new Set(afterThis.filter(item => item.anchor.blockId === change.anchor.blockId
      && compareDocumentBodyMarkerAnchors(item.anchor, change.anchor) === 0).map(item => item.id))
    const anchor = documentNoteDeletionAsAnchor(model, change), target = documentRevisionTargets(model).get(anchor.blockId)!
    setDocumentRevisionState(model, { ...state, noteDeletions: state.noteDeletions?.filter(item => item.id !== id) })
    const before = cloneModel(model)
    restoreResources(model, change)
    const scoped = target.host ? documentModelForStoredBlockHost(model, target.host) : model
    const { host: _host, ...point } = target, caret = { ...point, offset: anchor.startOffset }
    const reference = cloneModel(change.reference)
    const hasMarkers = documentNoteBodyMarkerCollection(documentRevisionTargetBlock(model, target)!) !== undefined
    replaceSelectionText(scoped, { anchor: caret, focus: caret }, reference.text, undefined,
      { sourceNoteRanks: { start: change.anchor.noteReferenceCount, end: change.anchor.noteReferenceCount },
        ...(hasMarkers ? { sourceBodyMarkerCounts: { start: change.anchor.bodyMarkerCount, end: change.anchor.bodyMarkerCount } } : {}) }, [reference])
    if (target.host) applyDocumentBlockHostModel(model, target.host, scoped, { stored: true })
    const root = model[change.noteKind === DocNoteKind.Footnote ? 'footnotes' : 'endnotes']![change.noteId]!
    root.referenceBlockId = anchor.blockId; root.referenceRunId = reference.id
    renumberDocumentNotes(model)
    reconcileDocumentRevisionsAfterEdit(before, model, { userId: change.authorId ?? change.author, trackingOverride: false })
    const next = documentRevisionState(model), saved = change.archive.revisions
    let remaining = next.noteDeletions
    if (trailing.size) {
      const restored = documentNoteReferenceRecords(model).find(entry => entry.kind === change.noteKind && entry.note.id === change.noteId)!
      const rank = documentNoteReferenceOffsets(restored.block.runs).findIndex(item => item.runId === reference.id)
      if (rank < 0) throw new RangeError('恢复注释缺少真实引用序位。')
      remaining = remaining?.map(item => !trailing.has(item.id) ? item : { ...item, anchor: { ...item.anchor,
        offset: restored.offset + restored.run.text.length, noteReferenceCount: rank + 1, bodyMarkerCount: change.anchor.bodyMarkerCount } })
    }
    setDocumentRevisionState(model, { ...next, changes: appendUnique(next.changes, saved.changes),
      paragraphFormats: appendUnique(next.paragraphFormats, saved.paragraphFormats ?? []),
      notes: appendUnique(next.notes, saved.notes ?? []), paragraphs: appendUnique(next.paragraphs, saved.paragraphs ?? []),
      noteDeletions: appendUnique(remaining, saved.noteDeletions ?? []),
      noteMoves: appendUnique(next.noteMoves, saved.noteMoves ?? []),
      bodyMarkers: appendUnique(next.bodyMarkers, saved.bodyMarkers ?? []), unresolved: appendUnique(next.unresolved, saved.unresolved) })
  }
}

/** Once a source container has no original counterpart, keep its external
 * target reviewable as an insertion instead of silently dropping the move. */
export function retireDocumentNoteMovementSources(model: DocumentModel, retiredBlocks: ReadonlySet<string>): void {
  const state = documentRevisionState(model)
  const insertion = (move: DocumentNoteMovementRevision): DocumentNoteInsertionRevision => ({ id: move.id, kind: 'insertion',
    noteKind: move.noteKind, noteId: move.noteId, blockId: move.blockId, referenceRunId: move.referenceRunId,
    author: move.author, authorId: move.authorId, date: move.date })
  const promote = (change: DocumentNoteDeletionRevision): DocumentNoteDeletionRevision => {
    const saved = change.archive.revisions, moved = (saved.noteMoves ?? []).filter(move => retiredBlocks.has(move.from.blockId))
    return { ...change, archive: { ...change.archive, revisions: { ...saved,
      noteMoves: saved.noteMoves?.filter(move => !retiredBlocks.has(move.from.blockId)),
      notes: appendUnique(saved.notes, moved.map(insertion)), noteDeletions: saved.noteDeletions?.map(promote) } } }
  }
  const moved = (state.noteMoves ?? []).filter(move => retiredBlocks.has(move.from.blockId))
  setDocumentRevisionState(model, { ...state, noteMoves: state.noteMoves?.filter(move => !retiredBlocks.has(move.from.blockId)),
    notes: appendUnique(state.notes, moved.map(insertion)), noteDeletions: state.noteDeletions?.map(promote) })
}

/** A single decision can edit an original reference in retained content.
 * Restore its actual graph, use the existing mutation, and remove it again
 * under the original deletion identity. Later live edits are never replayed
 * from an old document snapshot. ONLYOFFICE Annotations.cpp (17bd0351)
 * retains nested del/moveFrom/moveTo ranges in this same content graph. */
export function withRestoredDocumentNoteRevisionArchives(model: DocumentModel, sourceBlockIds: readonly string[], mutate: () => void,
  revisionIds: readonly string[] = []): void {
  const restore: DocumentNoteDeletionRevision[] = [], seen = new Set<string>()
  const chains = [...sourceBlockIds.map(blockId => documentNoteRevisionArchivedBlock(model, blockId)?.chain ?? []),
    ...revisionIds.map(id => documentNoteRevisionArchiveOwnerForRevision(model, id)?.chain ?? [])]
  for (const chain of chains) for (const change of chain) {
    if (seen.has(change.id)) continue
    seen.add(change.id); restore.push(cloneModel(change))
  }
  for (const change of restore) resolveDocumentNoteDeletions(model, new Set([change.id]), 'reject')
  mutate()
  while (restore.length) {
    // Rejected moves can change parentage. Seal children before their current
    // parents, rather than assuming the old restore order is still correct.
    const index = restore.findIndex(original => {
      const property = original.noteKind === DocNoteKind.Footnote ? 'footnotes' : 'endnotes'
      if (!model[property]?.[original.noteId]) return true
      const graph = documentNoteOwnedGraph(model, original.noteKind, original.noteId)
      return !restore.some(other => other.id !== original.id && graph.notes.has(JSON.stringify([other.noteKind, other.noteId])))
    })
    if (index < 0) throw new RangeError('单条修订的删除归档无法按当前注释归属重新封装。')
    const original = restore.splice(index, 1)[0]!
    const property = original.noteKind === DocNoteKind.Footnote ? 'footnotes' : 'endnotes'
    // Rejecting a retained insertion cancels its entity and the deletion that
    // only wrapped it. Outer owners are still resealed with their own content.
    if (!model[property]?.[original.noteId]) continue
    const previous = documentRevisionState(model)
    const retainedInsertions = (previous.notes ?? []).filter(change => change.noteKind === original.noteKind && change.noteId === original.noteId)
    if (retainedInsertions.length) setDocumentRevisionState(model, { ...previous, notes: previous.notes?.filter(change => !retainedInsertions.includes(change)) })
    // Reconciliation skips already decided candidates. Resealing is a new
    // tracked deletion, so give it a fresh candidate and keep the outer
    // review decision's marker intact for the transaction publisher.
    const before = cloneModel(model), candidate = cloneModel(model)
    if (!deleteDocumentNote(candidate, original.noteKind, original.noteId)) throw new RangeError('单条修订无法恢复原注释删除归档。')
    reconcileDocumentRevisionsAfterEdit(before, candidate, { userId: original.authorId ?? original.author, author: original.author,
      date: original.date, trackingOverride: true })
    const state = documentRevisionState(candidate), oldIds = new Set((previous.noteDeletions ?? []).map(change => change.id))
    const sealed = state.noteDeletions?.find(change => !oldIds.has(change.id) && change.noteKind === original.noteKind && change.noteId === original.noteId)
    if (!sealed) throw new RangeError('单条修订没有生成真实的注释删除归档。')
    setDocumentRevisionState(candidate, { ...state, noteDeletions: state.noteDeletions?.map(change => change.id === sealed.id
      ? { ...change, id: original.id, author: original.author, authorId: original.authorId, date: original.date,
        archive: { ...change.archive, revisions: { ...change.archive.revisions, notes: appendUnique(change.archive.revisions.notes,
          retainedInsertions.map(insertion => ({ ...insertion, blockId: change.anchor.blockId, referenceRunId: change.reference.id }))) } } } : change) })
    for (const key of Object.keys(model)) if (!Object.hasOwn(candidate, key)) Reflect.deleteProperty(model, key)
    Object.assign(model, candidate)
  }
}

export function rebaseDocumentNoteDeletionReviewAnchors(model: DocumentModel, blockId: string,
  edit: Parameters<typeof rebaseDocumentRevisionsForEdit>[1]): void {
  const state = documentRevisionState(model)
  if (!state.noteDeletions?.some(change => change.anchor.blockId === blockId)) return
  const noteDeletions = state.noteDeletions.map(change => {
    if (change.anchor.blockId !== blockId) return change
    const point: DocumentTrackedRevision = { id: change.id, kind: 'deletion', runs: [], author: change.author, blockId,
      startOffset: change.anchor.offset, endOffset: change.anchor.offset,
      startNoteReferenceCount: change.anchor.noteReferenceCount, endNoteReferenceCount: change.anchor.noteReferenceCount,
      startBodyMarkerCount: change.anchor.bodyMarkerCount, endBodyMarkerCount: change.anchor.bodyMarkerCount }
    const next = rebaseDocumentRevisionsForEdit([point], edit)[0]!
    return { ...change, anchor: { blockId, offset: next.startOffset, noteReferenceCount: next.startNoteReferenceCount ?? 0, bodyMarkerCount: next.startBodyMarkerCount ?? 0 } }
  })
  setDocumentRevisionState(model, { ...state, noteDeletions })
}

export function projectDocumentNoteDeletionMarkup(model: DocumentModel): void {
  const changes = documentRevisionState(model).noteDeletions ?? []
  resolveDocumentNoteDeletions(model, new Set(changes.map(change => change.id)), 'reject')
  const ids = new Set(changes.map(change => JSON.stringify([change.noteKind, change.noteId])))
  for (const ref of documentNoteReferenceRecords(model)) if (ids.has(JSON.stringify([ref.kind, ref.note.id]))) ref.run.strike = true
}
