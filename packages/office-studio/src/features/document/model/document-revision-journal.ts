import { DocRevisionKind } from '../../../domain/document-kinds'
import type { DocumentBlock } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { equivalentModelData } from '../../../platform/commands/model-equivalence'
import { sameDocumentBlockHost, type DocumentAuxiliaryBlockHost } from './document-block-host'
import type { DocumentBodyMarkerAnchor } from './document-body-marker-revisions'
import { documentId, runText } from './document-model'
import { assertDocumentNoteReferenceBoundaryRank, documentNoteReferenceOffsets } from './document-note-boundary'
import { assertDocumentNoteReferenceOffsets, documentNoteReferenceOffsetsAfterTextEdit } from './document-note-boundary-edit'
import { documentNoteBodyMarkerBoundaryCount, validateDocumentNoteBodyMarkerCollection } from './document-note-body-marker'
import { planDocumentNoteBodyMarkersForRangeEdit } from './document-note-body-marker-edit'
import { documentNoteReferenceEmptyRemovalRange, documentNoteReferenceEmptyReplacementAffinity, documentNoteReferenceInsertionAffinity } from './document-note-insertion-affinity'
import { assertDocumentRevisionBlockBoundaryEdit, documentRevisionParagraphBoundaries, documentRevisionParagraphBoundary,
  mapDocumentRevisionBlockBoundary, mapDocumentRevisionBlockRange, type DocumentRevisionParagraphBoundary } from './document-revision-block-boundaries'
import { rebaseDocumentRevisionsForEdit, splitDocumentRevisionsAtBodyMarkers,
  type DocumentRevisionBoundaryEdit, type DocumentRevisionTextEditHint, type DocumentTrackedRevision } from './document-revisions'

interface OwnedParagraph { block: DocumentBlock; host?: DocumentAuxiliaryBlockHost }
interface JournalParagraph { geometry: DocumentRevisionParagraphBoundary; host?: DocumentAuxiliaryBlockHost }
interface JournalTextEdit { paragraph: DocumentRevisionParagraphBoundary; edit: Parameters<typeof rebaseDocumentRevisionsForEdit>[1] }
type CaptureTextEdit = (blockId: string, changes: DocumentTrackedRevision[], edit: JournalTextEdit['edit'],
  hint: DocumentRevisionTextEditHint) => DocumentTrackedRevision[]

const invalid = () => new RangeError('段落修订日志与实际前后文字、引用或正文标记不一致。')
const sameGeometry = (left: DocumentRevisionParagraphBoundary, right: DocumentRevisionParagraphBoundary) => left.id === right.id
  && left.text === right.text && equivalentModelData(left.noteReferences, right.noteReferences)
  && equivalentModelData(left.markers, right.markers) && (left.markers.length === 0 && right.markers.length === 0 || left.markerKind === right.markerKind)

/** Only connected structural edits that carry pending text need this replay.
 * Other paragraphs retain the ordinary inline reconciliation path. */
function journalBlocks(changes: readonly DocumentTrackedRevision[], entries: readonly DocumentRevisionBoundaryEdit[], capture: boolean): Set<string> {
  const parents = new Map<string, string>()
  const root = (id: string): string => {
    let current = id
    while (parents.get(current) !== current) current = parents.get(current)!
    let child = id
    while (child !== current) { const next = parents.get(child)!; parents.set(child, current); child = next }
    return current
  }
  for (const entry of entries) if (entry.kind === 'blocks') {
    const ids = [...entry.edit.before, ...entry.edit.after].map(paragraph => paragraph.id)
    for (const id of ids) if (!parents.has(id)) parents.set(id, id)
    for (const id of ids.slice(1)) parents.set(root(id), root(ids[0]!))
  }
  const selected = new Set(changes.filter(change => parents.has(change.blockId)).map(change => root(change.blockId)))
  if (capture) for (const entry of entries) {
    if (entry.kind === 'text' && entry.edit.beforeRuns && parents.has(entry.blockId)) selected.add(root(entry.blockId))
  }
  return new Set([...parents.keys()].filter(id => selected.has(root(id))))
}

function textEdit(source: DocumentRevisionParagraphBoundary, hint: DocumentRevisionTextEditHint): JournalTextEdit {
  if (hint.beforeRuns && (runText(hint.beforeRuns) !== source.text
    || !equivalentModelData(documentNoteReferenceOffsets(hint.beforeRuns), source.noteReferences))) throw invalid()
  const startRank = assertDocumentNoteReferenceBoundaryRank(source.noteReferences, hint.start, hint.sourceNoteRanks?.start)
  const endRank = assertDocumentNoteReferenceBoundaryRank(source.noteReferences, hint.end, hint.sourceNoteRanks?.end)
  const start = documentRevisionParagraphBoundary(source, hint.start, startRank, hint.sourceBodyMarkerCounts?.start, true)
  const end = documentRevisionParagraphBoundary(source, hint.end, endRank, hint.sourceBodyMarkerCounts?.end,
    hint.start === hint.end && startRank === endRank)
  if (hint.start > hint.end || startRank > endRank || start.bodyMarkerCount > end.bodyMarkerCount
    || hint.bodyMarkerTotals && hint.bodyMarkerTotals.before !== source.markers.length) throw invalid()
  const text = source.text.slice(0, hint.start) + hint.text + source.text.slice(hint.end)
  const references = hint.afterNoteReferences ? cloneModel([...hint.afterNoteReferences])
    : documentNoteReferenceOffsetsAfterTextEdit(source.noteReferences, hint.start, hint.end, hint.text.length, { start: startRank, end: endRank })
  assertDocumentNoteReferenceOffsets(references, text)
  const target = { id: source.id, text, noteReferences: references, absoluteStart: 0, absoluteEnd: text.length }
  const removed = hint.start === hint.end ? documentNoteReferenceEmptyRemovalRange(source.noteReferences,
    new Set(references.map(reference => reference.runId)), hint.start) : undefined
  const insertion = hint.start === hint.end && !removed ? documentNoteReferenceInsertionAffinity(source.noteReferences, [target], hint.start, hint.text.length) : undefined
  const replacement = removed ? documentNoteReferenceEmptyReplacementAffinity(source.noteReferences, [target], hint.start, hint.text.length, removed) : undefined
  const collection = source.markerKind ? { version: 1 as const, kind: source.markerKind, markers: source.markers } : undefined
  const planned = hint.afterBodyMarkers === undefined && collection ? planDocumentNoteBodyMarkersForRangeEdit(
    [{ ...source, absoluteStart: 0, absoluteEnd: source.text.length, collection }], [target], {
      firstId: source.id, start: hint.start, end: hint.end, startRank, endRank, insertedLength: hint.text.length,
      outputIds: new Set([source.id]), bodyMarkerCounts: hint.sourceBodyMarkerCounts,
    }, insertion, replacement).get(source.id) : undefined
  const markers = hint.afterBodyMarkers ? cloneModel([...hint.afterBodyMarkers]) : planned?.markers ?? []
  const markerKind = hint.bodyMarkerKind ?? planned?.kind ?? source.markerKind
  if (markerKind) validateDocumentNoteBodyMarkerCollection({ version: 1, kind: markerKind, markers }, text, references)
  else if (markers.length) throw invalid()
  if (hint.bodyMarkerTotals && hint.bodyMarkerTotals.after !== markers.length) throw invalid()
  const afterEndNoteReferenceCount = references.length - (source.noteReferences.length - endRank)
  const afterEndBodyMarkerCount = markers.length - (source.markers.length - end.bodyMarkerCount)
  documentNoteBodyMarkerBoundaryCount(markers, hint.start + hint.text.length, afterEndNoteReferenceCount, afterEndBodyMarkerCount, false)
  return { paragraph: { id: source.id, text, absoluteStart: 0, noteReferences: references, markers, ...(markerKind ? { markerKind } : {}) },
    edit: { beforeStart: hint.start, beforeEnd: hint.end, afterStart: hint.start, afterEnd: hint.start + hint.text.length,
      startNoteReferenceCount: startRank, endNoteReferenceCount: endRank, afterEndNoteReferenceCount,
      startBodyMarkerCount: start.bodyMarkerCount, endBodyMarkerCount: end.bodyMarkerCount, afterEndBodyMarkerCount } }
}

function anchor(change: DocumentTrackedRevision, end = false): DocumentBodyMarkerAnchor {
  return { blockId: change.blockId, offset: end ? change.endOffset : change.startOffset,
    noteReferenceCount: (end ? change.endNoteReferenceCount : change.startNoteReferenceCount) ?? 0,
    bodyMarkerCount: (end ? change.endBodyMarkerCount : change.startBodyMarkerCount) ?? 0 }
}

function withAnchors(change: DocumentTrackedRevision, start: DocumentBodyMarkerAnchor, end = start): DocumentTrackedRevision {
  if (start.blockId !== end.blockId) throw invalid()
  return { ...change, blockId: start.blockId, startOffset: start.offset, endOffset: end.offset,
    startNoteReferenceCount: start.noteReferenceCount, endNoteReferenceCount: end.noteReferenceCount,
    startBodyMarkerCount: start.bodyMarkerCount, endBodyMarkerCount: end.bodyMarkerCount }
}

/** Pending intervals follow the successful mutation journal once. Geometry is
 * checked against both snapshots, so an unknown write cannot masquerade as a
 * merge and attach a retained deletion to unrelated text or another story. */
export function replayDocumentRevisionBoundaryJournal(sources: ReadonlyMap<string, OwnedParagraph>, destinations: ReadonlyMap<string, OwnedParagraph>,
  changes: readonly DocumentTrackedRevision[], entries: readonly DocumentRevisionBoundaryEdit[],
  capture?: CaptureTextEdit): { blocks: Set<string>; changes: DocumentTrackedRevision[] } {
  const blocks = journalBlocks(changes, entries, capture !== undefined), working = new Map<string, JournalParagraph>()
  if (!blocks.size) return { blocks, changes: [] }
  for (const id of blocks) {
    const source = sources.get(id)
    if (source) working.set(id, { geometry: documentRevisionParagraphBoundaries([source.block])[0]!, host: source.host })
  }
  let pending = changes.filter(change => blocks.has(change.blockId)).flatMap(change => {
    const source = sources.get(change.blockId), paragraph = working.get(change.blockId)?.geometry
    if (!source || !paragraph) throw invalid()
    return splitDocumentRevisionsAtBodyMarkers(source.block, [change]).map(piece => withAnchors(piece,
      documentRevisionParagraphBoundary(paragraph, piece.startOffset, piece.startNoteReferenceCount, piece.startBodyMarkerCount, true),
      documentRevisionParagraphBoundary(paragraph, piece.endOffset, piece.endNoteReferenceCount, piece.endBodyMarkerCount, piece.kind === DocRevisionKind.Deletion)))
  })
  for (const entry of entries) {
    if (entry.kind === 'text') {
      if (!blocks.has(entry.blockId)) continue
      const source = working.get(entry.blockId)
      if (!source) throw invalid()
      const operation = textEdit(source.geometry, entry.edit)
      if (!sameGeometry(source.geometry, operation.paragraph)) {
        const previous = pending.filter(change => change.blockId === entry.blockId)
        const next = capture && entry.edit.beforeRuns ? capture(entry.blockId, previous, operation.edit, entry.edit)
          : rebaseDocumentRevisionsForEdit(previous, operation.edit)
        pending = [...pending.filter(change => change.blockId !== entry.blockId), ...next]
      }
      working.set(entry.blockId, { ...source, geometry: operation.paragraph })
      continue
    }
    if (!entry.edit.before.some(paragraph => blocks.has(paragraph.id))) continue
    const edit = entry.edit
    assertDocumentRevisionBlockBoundaryEdit(edit)
    const owner = working.get(edit.before[0]!.id)
    if (!owner) throw invalid()
    const sourceIds = new Set(edit.before.map(paragraph => paragraph.id))
    for (const paragraph of edit.before) {
      const source = working.get(paragraph.id)
      if (!source || !sameDocumentBlockHost(source.host, owner.host) || !sameGeometry(source.geometry, paragraph)) throw invalid()
    }
    for (const paragraph of edit.after) {
      const prior = working.get(paragraph.id)
      // Removing the final block creates a real empty caret paragraph. It has
      // no source geometry to preserve, but cannot introduce unjournaled text
      // or claim an existing paragraph from another component.
      const retainedRemoval = prior ? sameGeometry(prior.geometry, paragraph)
        : !sources.has(paragraph.id) && !paragraph.text && !paragraph.noteReferences.length && !paragraph.markers.length
      if (edit.kind === 'remove' && !retainedRemoval
        || prior && !sameDocumentBlockHost(prior.host, owner.host) || edit.kind === 'range' && prior && !sourceIds.has(paragraph.id)) throw invalid()
    }
    pending = pending.flatMap(change => {
      if (!sourceIds.has(change.blockId)) return [change]
      if (change.kind === DocRevisionKind.Deletion) return [withAnchors(change, mapDocumentRevisionBlockBoundary(anchor(change), edit)!)]
      const pieces = mapDocumentRevisionBlockRange(anchor(change), anchor(change, true), edit)!
      return pieces.map((piece, index) => withAnchors({ ...change, id: index ? documentId('revision') : change.id }, piece.start, piece.end))
    })
    for (const id of sourceIds) working.delete(id)
    for (const paragraph of edit.after) working.set(paragraph.id, { geometry: { ...paragraph, absoluteStart: 0 }, host: owner.host })
  }
  for (const [id, source] of working) {
    const destination = destinations.get(id)
    if (!destination || !sameDocumentBlockHost(source.host, destination.host)
      || !sameGeometry(source.geometry, documentRevisionParagraphBoundaries([destination.block])[0]!)) throw invalid()
  }
  for (const id of blocks) if (destinations.has(id) && !working.has(id)) throw invalid()
  return { blocks, changes: pending }
}
