import { DocHostKind } from '../../../domain/document-kinds'
import type { DocumentModel } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { sameDocumentBlockHost } from '../model/document-block-host'
import { compareDocumentBodyMarkerAnchors } from '../model/document-body-marker-revisions'
import { documentNoteBodyMarkerBoundaryCount, documentNoteBodyMarkerCollection } from '../model/document-note-body-marker'
import { assertDocumentNoteReferenceBoundaryRank, documentNoteReferenceOffsets } from '../model/document-note-boundary'
import type { DocumentNoteMoveDestination, DocumentNoteMoveSource } from '../model/document-note-movements'
import { documentNoteOwnedGraph } from '../model/document-note-revisions'
import { collapsedSelection, runText, type DocumentPoint } from '../model/document-model'
import { documentRevisionTargetBlock, documentRevisionTargets, prepareDocumentRevisionCandidate } from '../model/document-revisions'
import { isDocumentTextBoundary } from '../model/document-story'
import { documentModelForStoredBlockHost, applyDocumentBlockHostModel, resolveDocumentBlockHost } from '../services/document-block-host'
import { replaceSelectionText } from '../services/document-text-replacement'
import { documentNoteReferenceRecords } from './document-note-references'
import { renumberDocumentNotes } from './document-note-reference-sync'
import type { DocumentNoteKind } from './document-note-types'

/** Move only the indivisible reference; its note, bookmarks, comments and
 * drawings keep the same identities in the authoritative note story. */
export function relocateDocumentNoteReference(model: DocumentModel, kind: DocumentNoteKind, noteId: string,
  destination: DocumentNoteMoveDestination): DocumentNoteMoveSource | undefined {
  const source = documentNoteReferenceRecords(model).find(entry => entry.kind === kind && entry.note.id === noteId)
  if (!source?.point || source.linked) throw new RangeError('此注释没有可移动的真实引用。')
  const target = documentRevisionTargets(model).get(destination.blockId)
  const block = target && documentRevisionTargetBlock(model, target)
  if (!target || !block || !sameDocumentBlockHost(target.host, destination.host)
    || !isDocumentTextBoundary(runText(block.runs), destination.offset)) throw new RangeError('注释移动需要使用目标真实内容区中的有效文字边界。')
  if (target.host && resolveDocumentBlockHost(model, target.host).linked) throw new RangeError('请先取消目标页眉页脚的“链接到前一节”再移动注释。')
  if (target.host?.kind === DocHostKind.Note && documentNoteOwnedGraph(model, kind, noteId).notes.has(JSON.stringify([target.host.noteKind, target.host.noteId]))) {
    throw new RangeError('注释引用不能移入自身正文或后代注释。')
  }
  const references = documentNoteReferenceOffsets(source.block.runs)
  const rank = references.findIndex(entry => entry.runId === source.run.id)
  const sourceMarkers = documentNoteBodyMarkerCollection(source.block)?.markers
  const from = { blockId: source.block.id, offset: source.offset,
    noteReferenceCount: assertDocumentNoteReferenceBoundaryRank(references, source.offset, rank),
    bodyMarkerCount: documentNoteBodyMarkerBoundaryCount(sourceMarkers ?? [], source.offset, rank, undefined, true) }
  const end = { ...from, offset: source.offset + source.run.text.length, noteReferenceCount: rank + 1,
    bodyMarkerCount: documentNoteBodyMarkerBoundaryCount(sourceMarkers ?? [], source.offset + source.run.text.length, rank + 1, undefined, false) }
  const targetRank = assertDocumentNoteReferenceBoundaryRank(documentNoteReferenceOffsets(block.runs), destination.offset, destination.noteReferenceCount)
  const destinationMarkers = documentNoteBodyMarkerCollection(block)?.markers
  const to = { blockId: block.id, offset: destination.offset, noteReferenceCount: targetRank,
    bodyMarkerCount: documentNoteBodyMarkerBoundaryCount(destinationMarkers ?? [], destination.offset, targetRank, destination.bodyMarkerCount, true) }
  const sameHost = sameDocumentBlockHost(source.host, target.host)
  const sameBlock = from.blockId === to.blockId, afterSource = sameBlock && compareDocumentBodyMarkerAnchors(to, end) >= 0
  if (sameBlock && compareDocumentBodyMarkerAnchors(to, from) >= 0 && compareDocumentBodyMarkerAnchors(to, end) <= 0) return
  const reference = cloneModel(source.run)
  // The preparatory note command owns its detached candidate before the
  // transaction actor is bound. Keep the concrete reference geometry journal.
  prepareDocumentRevisionCandidate(model, { userId: '', trackingOverride: true })
  const scoped = source.host ? documentModelForStoredBlockHost(model, source.host) : model
  const { host: _host, ...point } = target
  replaceSelectionText(scoped, { anchor: source.point, focus: { ...source.point, offset: end.offset } }, '', undefined, {
    sourceNoteRanks: { start: rank, end: rank + 1 },
    ...(sourceMarkers ? { sourceBodyMarkerCounts: { start: from.bodyMarkerCount, end: end.bodyMarkerCount } } : {}),
  }, [])
  if (source.host && !sameHost) applyDocumentBlockHostModel(model, source.host, scoped, { stored: true })
  // The second scope is built after publishing the source edit into this
  // detached candidate. This keeps comments, bookmarks and tracking journals
  // from either host when their reference changes in the same transaction.
  const destinationModel = sameHost ? scoped : target.host ? documentModelForStoredBlockHost(model, target.host) : model
  const caret: DocumentPoint = { ...point, offset: to.offset - (afterSource ? reference.text.length : 0) }
  const nextRank = to.noteReferenceCount - Number(afterSource), nextMarker = to.bodyMarkerCount - (afterSource ? end.bodyMarkerCount - from.bodyMarkerCount : 0)
  replaceSelectionText(destinationModel, collapsedSelection(caret), reference.text, undefined, {
    sourceNoteRanks: { start: nextRank, end: nextRank },
    ...(destinationMarkers ? { sourceBodyMarkerCounts: { start: nextMarker, end: nextMarker } } : {}),
  }, [reference])
  if (target.host) applyDocumentBlockHostModel(model, target.host, destinationModel, { stored: true })
  renumberDocumentNotes(model)
  const current = documentNoteReferenceRecords(model).find(item => item.kind === kind && item.note.id === noteId)
  if (!current || current.block.id !== to.blockId || current.run.id !== reference.id) throw new RangeError('注释移动未能保留目标引用身份。')
  return { noteKind: kind, noteId, from, reference, ...(source.host ? { host: source.host } : {}) }
}
