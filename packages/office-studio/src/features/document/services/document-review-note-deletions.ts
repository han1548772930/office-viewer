import type { DocumentModel } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { equivalentModelData } from '../../../platform/commands/model-equivalence'
import { runText } from '../model/document-model'
import { sameDocumentBlockHost } from '../model/document-block-host'
import { documentBookmarkMetadata, setDocumentBookmarks } from '../model/document-bookmark-anchors'
import { documentNoteReferenceOffsets, assertDocumentNoteReferenceBoundaryRank } from '../model/document-note-boundary'
import { documentNoteBodyMarkerBoundaryCount, documentNoteBodyMarkerCollection } from '../model/document-note-body-marker'
import { documentNoteDeletionText, type DocumentNoteDeletionRevision } from '../model/document-note-deletions'
import { documentRevisionState, documentRevisionTargets, documentRevisionTargetBlock, setDocumentRevisionState,
  reconcileDocumentRevisionsAfterEdit, rebaseDocumentRevisionsForEdit, type DocumentTrackedRevision } from '../model/document-revisions'
import { normalizeDocumentDrawingState } from '../shapes/document-drawing-state'
import { readOfficeEmbedResource, writeOfficeEmbedResource } from '../../embedding/office-embed-model'
import { renumberDocumentNotes } from '../notes/document-note-reference-sync'
import { documentNoteReferenceRecords } from '../notes/document-note-references'
import { documentModelForStoredBlockHost, applyDocumentBlockHostModel } from './document-block-host'
import { replaceSelectionText } from './document-text-replacement'
import { isDocumentTextBoundary } from '../model/document-story'
import { compareDocumentBodyMarkerAnchors } from '../model/document-body-marker-revisions'

export function documentNoteDeletionAsAnchor(model: DocumentModel, change: DocumentNoteDeletionRevision): DocumentTrackedRevision {
  if (change.kind !== 'deletion' || !change.id || !['footnote', 'endnote'].includes(change.noteKind)) throw new TypeError('注释删除修订类型或身份无效。')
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
    const property = entry.kind === 'footnote' ? 'footnotes' : 'endnotes'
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
    setDocumentRevisionState(model, { ...state, noteDeletions: state.noteDeletions?.filter(change => !ids.has(change.id)) }); return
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
    const root = model[change.noteKind === 'footnote' ? 'footnotes' : 'endnotes']![change.noteId]!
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
      notes: appendUnique(next.notes, saved.notes ?? []), paragraphs: appendUnique(next.paragraphs, saved.paragraphs ?? []),
      noteDeletions: appendUnique(remaining, saved.noteDeletions ?? []),
      noteMoves: appendUnique(next.noteMoves, saved.noteMoves ?? []),
      bodyMarkers: appendUnique(next.bodyMarkers, saved.bodyMarkers ?? []), unresolved: appendUnique(next.unresolved, saved.unresolved) })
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
