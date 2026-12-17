import { DocHostKind } from '../../../domain/document-kinds'
import type { DocumentModel } from '../../../domain/model'
import { documentBodyMarkerRecords, type DocumentBodyMarkerAnchor } from '../model/document-body-marker-revisions'
import { documentNoteBodyMarkerBoundaryCount, documentNoteBodyMarkerCollection, setDocumentNoteBodyMarkers } from '../model/document-note-body-marker'
import { documentNoteReferenceOffsets, assertDocumentNoteReferenceBoundaryRank } from '../model/document-note-boundary'
import { documentRevisionTargets, documentRevisionTargetBlock, noteDocumentRevisionTextEdit } from '../model/document-revisions'
import { documentBlockHostId } from '../model/document-block-host'
import { runText } from '../model/document-model'
import { isDocumentTextBoundary } from '../model/document-story'
import { applyDocumentBlockHostModel, documentModelForStoredBlockHost } from '../services/document-block-host'
import { assertDocumentTextSelectionEditable } from '../services/document-text-formatting'
import type { DocumentNoteMutationRequest } from './document-note-types'

export type DocumentNoteBodyMarkerMutation = Extract<DocumentNoteMutationRequest, { type: 'edit-body-marker' }>

/** The symbol's UTF-16 position and independent native order both take part
 * in revision capture. Rebuild the note's compatibility projection once. */
export function editDocumentNoteBodyMarker(model: DocumentModel, request: DocumentNoteBodyMarkerMutation): void {
  const record = documentBodyMarkerRecords(model).get(request.markerId)
  if (!record || record.noteKind !== request.kind || record.noteId !== request.noteId) throw new RangeError('正文标记已失效。')
  const host = { kind: 'note' as const, noteKind: request.kind, noteId: request.noteId }
  const targets = documentRevisionTargets(model)
  const location = (anchor: DocumentBodyMarkerAnchor) => {
    const target = targets.get(anchor.blockId), block = target && documentRevisionTargetBlock(model, target)
    if (!target || !block || target.host?.kind !== DocHostKind.Note
      || !isDocumentTextBoundary(runText(block.runs), anchor.offset)) {
      throw new RangeError('正文标记需要位于注释正文中的有效文字边界。')
    }
    const { host: _host, ...point } = target
    const caret = { ...point, offset: anchor.offset }
    const scoped = documentModelForStoredBlockHost(model, target.host)
    assertDocumentTextSelectionEditable(scoped, { anchor: caret, focus: caret })
    const references = documentNoteReferenceOffsets(block.runs)
    assertDocumentNoteReferenceBoundaryRank(references, anchor.offset, anchor.noteReferenceCount)
    return { block, references, host: target.host,
      collection: documentNoteBodyMarkerCollection(block) ?? { version: 1 as const, kind: target.host.noteKind, markers: [] } }
  }
  const source = location(record), destination = request.destination && location(request.destination)
  const anchor = request.destination
  if (anchor && destination) {
    documentNoteBodyMarkerBoundaryCount(destination.collection.markers, anchor.offset, anchor.noteReferenceCount, anchor.bodyMarkerCount, false)
    if (source.block === destination.block && record.offset === anchor.offset && record.noteReferenceCount === anchor.noteReferenceCount
      && (record.bodyMarkerCount === anchor.bodyMarkerCount || record.bodyMarkerCount + 1 === anchor.bodyMarkerCount)) return
  }
  const change = (entry: ReturnType<typeof location>, point: DocumentBodyMarkerAnchor, remove: boolean) => {
    const markers = [...entry.collection.markers], count = markers.length
    if (remove) markers.splice(point.bodyMarkerCount, 1)
    // ONLYOFFICE's native model distinguishes footnoteRef/endnoteRef from the
    // main-text reference. Preserve this symbol's source formatting; the target
    // note owns its generated label and the writer emits its actual Ref kind.
    // Moving a symbol never converts either note entity or its main-text ID.
    else markers.splice(point.bodyMarkerCount, 0, { ...record.marker, offset: point.offset, noteReferenceCount: point.noteReferenceCount })
    setDocumentNoteBodyMarkers(entry.block, { ...entry.collection, markers })
    delete entry.block.metadata.html
    noteDocumentRevisionTextEdit(model, entry.block.id, { start: point.offset, end: point.offset, text: '', beforeRuns: entry.block.runs,
      sourceNoteRanks: { start: point.noteReferenceCount, end: point.noteReferenceCount }, afterNoteReferences: entry.references, trackableInsertion: false,
      sourceBodyMarkerCounts: { start: point.bodyMarkerCount, end: point.bodyMarkerCount + Number(remove) },
      bodyMarkerTotals: { before: count, after: markers.length }, afterBodyMarkers: markers, bodyMarkerKind: entry.collection.kind }, true)
  }
  change(source, record, true)
  if (anchor && destination) {
    const bodyMarkerCount = anchor.bodyMarkerCount - Number(source.block === destination.block && record.bodyMarkerCount < anchor.bodyMarkerCount)
    change(source.block === destination.block ? location({ ...anchor, bodyMarkerCount }) : destination, { ...anchor, bodyMarkerCount }, false)
  }
  const hosts = new Map([[documentBlockHostId(host), host], ...(destination ? [[documentBlockHostId(destination.host), destination.host] as const] : [])])
  for (const changedHost of hosts.values()) {
    applyDocumentBlockHostModel(model, changedHost, documentModelForStoredBlockHost(model, changedHost), { stored: true })
  }
}
