import { DocHostKind, DocRevisionKind, documentNotesByKind } from '../domain/document-kinds'
import type { DocumentBlock, DocumentModel, InlineRun } from '../domain/model'
import { runText } from '../features/document/model/document-model'
import { assertArchivedRowPictureOwners } from '../features/document/model/document-table-row-revisions'
import { canTrackDocumentInlineRuns, documentRevisionInlineText, documentRevisionState, documentRevisionTargets, documentRevisionTargetBlock, setDocumentRevisionState, sortDocumentRevisions,
  type DocumentRevisionState, type DocumentTrackedRevision } from '../features/document/model/document-revisions'
import { normalizeNativeDocumentReviewProtection, setNativeDocumentReviewProtection } from '../features/document/model/document-review-protection'
import { isDocumentTextBoundary } from '../features/document/model/document-story'
import { applyImportedDocumentParagraphRevisions } from './document-native-paragraph-revisions'
import { importedDocumentParagraphFormat } from './document-native-paragraph-formats'
import { documentBlockHostId, documentStoredBlockHosts } from '../features/document/model/document-block-host'
import { resolveDocumentStoredBlockHost } from '../features/document/services/document-block-host'
import { nativeDocumentRevisionBoundaries } from './document-native-revision-boundaries'
import { documentNoteBodyRunsWithoutSourceMarker } from '../features/document/model/document-note-body-marker-runs'
import { partitionDocumentContentControlNoteRuns } from '../features/document/model/content-control-note-boundary'
import { documentNoteReferenceRecords, type DocumentNoteReferenceRecord } from '../features/document/notes/document-note-references'
import { documentRunHasNoteReference } from '../features/document/model/document-note-reference'
import type { DocumentNoteInsertionRevision } from '../features/document/model/document-note-revisions'
import { parsedDocumentTextProjection } from './documentTextProjection'
import type { DocumentBodyMarkerRevision } from '../features/document/model/document-body-marker-revisions'
import { documentNoteBodyMarkerCollection, setDocumentNoteBodyMarkers, validateDocumentNoteBodyMarkerSource } from '../features/document/model/document-note-body-marker'
import { applyImportedDeletedNotes, importedDeletedNoteReference } from './document-native-note-deletions'
import { nativeDocumentNoteMoveGroup, pairImportedDocumentNoteMoves, type ImportedNoteMoveSide } from './document-native-note-movements'
import { importedDocumentTableRows, importedWholeDocumentTables } from './document-native-table-row-revisions'
import { importedDocumentTableFormats } from './document-native-table-formats'

function record(value: unknown): Record<string, unknown> {
  return value && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : {}
}
function rows(value: unknown): unknown[] { return Array.isArray(value) ? value : [] }
function string(value: unknown): string | undefined { return typeof value === 'string' ? value : undefined }

/** Duke supplies author, content and checked UTF-16 source references, through
 * the existing parser Worker. Promote only changes that match a model paragraph. */
export function applyImportedDocumentRevisions(model: DocumentModel, input: unknown, normalizeRun: (run: unknown, id: string) => InlineRun,
  normalizeBlock?: (block: unknown, id: string) => DocumentBlock): void {
  if (input === undefined) return
  const source = record(input)
  if (source.version !== 1 || typeof source.tracking !== 'boolean' || !Array.isArray(source.revisions)) throw new TypeError('原生文档修订数据无效。')
  const wholeTables = importedWholeDocumentTables(model, source.revisions, normalizeRun, normalizeBlock)
  const wholeTableMarkers = new Set(wholeTables.flatMap(item => item.native))
  const structural = applyImportedDocumentParagraphRevisions(model, source.revisions, normalizeRun)
  const tableRows = importedDocumentTableRows(model, source.revisions, normalizeRun, normalizeBlock)
  const tableFormats = importedDocumentTableFormats(model, source.revisions)
  const state: DocumentRevisionState = { version: 1, tracking: source.tracking, changes: [], unresolved: [],
    ...(structural.paragraphs.length ? { paragraphs: structural.paragraphs } : {}),
    ...(wholeTables.length ? { tableDeletions: wholeTables.map(item => item.change) } : {}) }
  const targets = documentRevisionTargets(model), pending = new Map<string, Array<{ revision: DocumentTrackedRevision; native: unknown }>>()
  const noteReferences = new Map(documentNoteReferenceRecords(model).map(reference => [reference.run.id, reference]))
  const pendingNotes: Array<{ revision: DocumentNoteInsertionRevision; native: unknown }> = []
  const pendingMarkers: Array<{ revision: DocumentBodyMarkerRevision; native: unknown }> = []
  const pendingFormats: Array<{ block: DocumentBlock; native: unknown; value: NonNullable<ReturnType<typeof importedDocumentParagraphFormat>> }> = []
  const pendingNoteDeletions: Parameters<typeof applyImportedDeletedNotes>[1][number][] = []
  const pendingNoteMoves: ImportedNoteMoveSide[] = [], nativeMoveCounts = new Map<string, number>()
  for (const native of source.revisions) {
    const group = nativeDocumentNoteMoveGroup(record(native))
    if (group) nativeMoveCounts.set(group, (nativeMoveCounts.get(group) ?? 0) + 1)
  }
  const boundaries = new Map<string, Record<string, unknown>>()
  if (source.boundaries !== undefined && !Array.isArray(source.boundaries)) throw new TypeError('原生修订边界证据无效。')
  for (const value of rows(source.boundaries)) {
    const boundary = record(value)
    if (typeof boundary.id !== 'string' || boundaries.has(boundary.id)) throw new TypeError('原生修订边界身份无效或重复。')
    boundaries.set(boundary.id, boundary)
  }
  const sourceKey = (ref: Record<string, unknown>) => JSON.stringify([ref.partName ?? '', ref.story ?? '', ref.nodeId ?? ''])
  const sourceOwners = new Map<string, string[]>(), hasSource = new Set<string>()
  for (const [id, target] of targets) {
    const block = documentRevisionTargetBlock(model, target)
    for (const value of rows(block?.metadata.sourceRefs ?? record(block?.metadata.source).sourceRefs)) {
      const ref = record(value)
      if (typeof ref.nodeId !== 'string') continue
      hasSource.add(id)
      const key = sourceKey(ref), owners = sourceOwners.get(key) ?? []
      if (!owners.includes(id)) owners.push(id)
      sourceOwners.set(key, owners)
    }
  }
  const unresolved = (id: string, revision: Record<string, unknown>, native: unknown) => {
    const blockIds = rows(revision.sourceRefs).flatMap(value => {
      const ref = record(value), owners = sourceOwners.get(sourceKey(ref))
      return owners ?? (typeof ref.nodeId === 'string' ? [ref.nodeId] : [])
    })
    state.unresolved.push({ id, kind: string(revision.kind) ?? 'unknown', scope: string(revision.scope) ?? 'unknown', blockIds, source: native })
  }
  for (const [index, native] of source.revisions.entries()) {
    const revision = record(native), id = string(revision.id) || `native-revision-${index + 1}`
    if (structural.marked.has(native)) {
      if (!structural.promoted.has(native)) unresolved(id, revision, native)
      continue
    }
    if (tableRows.has(native) || tableFormats.has(native) || wholeTableMarkers.has(native)) continue
    const refs = rows(revision.sourceRefs), ref = record(refs[0]), ownerId = string(ref.nodeId) ?? ''
    const owners = sourceOwners.get(sourceKey(ref))
    const target = owners?.length ? owners.length === 1 ? targets.get(owners[0]!) : undefined : hasSource.has(ownerId) ? undefined : targets.get(ownerId)
    const block = target && documentRevisionTargetBlock(model, target)
    const text = block && runText(block.runs), captured = string(revision.text)
    const kind = revision.kind
    const mapped = block && typeof ref.start === 'number' && typeof ref.end === 'number'
      ? nativeDocumentRevisionBoundaries(block, revision, { start: ref.start, end: ref.end }, boundaries.get(id)) : undefined
    const start = mapped?.startOffset, end = mapped?.endOffset
    let supported: DocumentTrackedRevision | undefined
    const matchesOwner = typeof ref.story === 'string' && (target?.host ? ref.story !== 'body' : ref.story === 'body')
    if (kind === 'formatting' && revision.scope === 'paragraph') {
      const value = block && matchesOwner && refs.length === 1 && ref.offsetEncoding === 'utf-16'
        ? importedDocumentParagraphFormat(block, revision, id, normalizeBlock) : undefined
      if (value) pendingFormats.push({ block: block!, native, value })
      else unresolved(id, revision, native)
      continue
    }
    const retainedBoundary = boundaries.get(id), parentSourceId = retainedBoundary?.parentDeletionSourceId
    let retainedReference: DocumentNoteReferenceRecord | undefined
    if ((kind === 'move_to' || kind === DocRevisionKind.Insertion) && typeof parentSourceId === 'string' && block && target && mapped && matchesOwner
      && revision.scope === 'text' && refs.length === 1 && ref.offsetEncoding === 'utf-16'
      && mapped.startOffset === mapped.endOffset && mapped.startNoteReferenceCount === mapped.endNoteReferenceCount
      && mapped.startBodyMarkerCount === mapped.endBodyMarkerCount) {
      const parent = pendingNoteDeletions.find(entry => record(entry.native).sourceId === parentSourceId
        && entry.revision.anchor.blockId === block.id && entry.revision.anchor.offset === mapped.startOffset
        && sourceKey(record(rows(record(entry.native).sourceRefs)[0])) === sourceKey(ref))
      const note = importedDeletedNoteReference(retainedBoundary?.retainedNoteReference, id, normalizeRun)
      const definition = note && documentNotesByKind(model, note.noteKind)?.[note.noteId]
      if (parent && note && definition && note.noteKind === parent.revision.noteKind && note.noteId === parent.revision.noteId
        && record(note.reference.metadata?.noteReference).customMark === record(parent.revision.reference.metadata?.noteReference).customMark) {
        const { host: _host, ...point } = target
        retainedReference = { kind: note.noteKind, note: definition, block, run: parent.revision.reference, runIndex: -1,
          offset: mapped.startOffset, point: { ...point, offset: mapped.startOffset },
          sectionId: target.host?.kind === DocHostKind.Story ? target.host.sectionId : 'first', ...(target.host ? { host: target.host } : {}) }
      }
    }
    if (kind === 'move_from' || kind === 'move_to') {
      const group = nativeDocumentNoteMoveGroup(revision), boundary = boundaries.get(id)
      const proof = boundary && boundary.moveName === revision.moveName ? boundary.movedNoteReference : undefined
      if (group && proof !== undefined && block && mapped && matchesOwner && revision.scope === 'text' && refs.length === 1
        && ref.offsetEncoding === 'utf-16' && mapped.startBodyMarkerCount === mapped.endBodyMarkerCount
        && mapped.startBodyMarkerCount !== undefined) {
        const note = importedDeletedNoteReference(proof, id, normalizeRun)
        const common = { group, id, native, author: string(revision.author) ?? '', date: string(revision.date) }
        if (note && kind === 'move_to' && retainedReference && retainedReference.kind === note.noteKind
          && retainedReference.note.id === note.noteId) {
          pendingNoteMoves.push({ ...common, side: 'to', reference: retainedReference,
            customMark: record(note.reference.metadata?.noteReference).customMark }); continue
        }
        if (note && kind === 'move_from' && mapped.startOffset === mapped.endOffset && mapped.startNoteReferenceCount === mapped.endNoteReferenceCount) {
          pendingNoteMoves.push({ ...common, side: 'from', note, ...(target?.host ? { host: target.host } : {}),
            origin: { blockId: block.id, offset: mapped.startOffset, noteReferenceCount: mapped.startNoteReferenceCount, bodyMarkerCount: mapped.startBodyMarkerCount } })
          continue
        }
        if (note && kind === 'move_to' && mapped.endNoteReferenceCount === mapped.startNoteReferenceCount + 1
          && captured === parsedDocumentTextProjection(block).sourceText.slice(Number(ref.start), Number(ref.end))) {
          const selected = partitionDocumentContentControlNoteRuns(block.runs, mapped).selected
          const runs = selected.filter(documentRunHasNoteReference), other = selected.filter(run => !documentRunHasNoteReference(run))
          const reference = runs.length === 1 && noteReferences.get(runs[0]!.id)
          if (reference && reference.kind === note.noteKind && reference.note.id === note.noteId && reference.block.id === block.id
            && !runText(other) && canTrackDocumentInlineRuns(other, true)) {
            pendingNoteMoves.push({ ...common, side: 'to', reference, customMark: record(note.reference.metadata?.noteReference).customMark })
            continue
          }
        }
      }
      unresolved(id, revision, native); continue
    }
    if (kind === DocRevisionKind.Insertion && retainedReference) {
      pendingNotes.push({ native, revision: { id, kind: 'insertion', noteKind: retainedReference.kind, noteId: retainedReference.note.id,
        blockId: block!.id, referenceRunId: retainedReference.run.id, author: string(revision.author) ?? '', date: string(revision.date) } })
      continue
    }
    if (block && mapped && matchesOwner && kind === DocRevisionKind.Deletion && revision.scope === 'text' && refs.length === 1
      && ref.offsetEncoding === 'utf-16' && mapped.startOffset === mapped.endOffset
      && mapped.startNoteReferenceCount === mapped.endNoteReferenceCount && mapped.startBodyMarkerCount === mapped.endBodyMarkerCount
      && mapped.startBodyMarkerCount !== undefined) {
      const proof = boundaries.get(id)?.deletedNoteReference
      if (proof !== undefined) {
        const reference = importedDeletedNoteReference(proof, id, normalizeRun)
        if (!reference) { unresolved(id, revision, native); continue }
        pendingNoteDeletions.push({ native, revision: { ...reference, id, kind,
          anchor: { blockId: block.id, offset: mapped.startOffset, noteReferenceCount: mapped.startNoteReferenceCount,
            bodyMarkerCount: mapped.startBodyMarkerCount }, ...(target?.host ? { host: target.host } : {}),
          author: string(revision.author) ?? '', date: string(revision.date) } })
        continue
      }
    }
    if (block && mapped && matchesOwner && target?.host?.kind === DocHostKind.Note && revision.scope === 'text' && refs.length === 1
      && ref.offsetEncoding === 'utf-16' && mapped.startOffset === mapped.endOffset
      && mapped.startNoteReferenceCount === mapped.endNoteReferenceCount) {
      const common = { id, noteKind: target.host.noteKind, noteId: target.host.noteId,
        author: string(revision.author) ?? '', date: string(revision.date) }
      const first = mapped.startBodyMarkerCount, last = mapped.endBodyMarkerCount
      if (kind === DocRevisionKind.Insertion && first !== undefined && last === first + 1
        && captured === parsedDocumentTextProjection(block).sourceText.slice(Number(ref.start), Number(ref.end))) {
        const marker = documentNoteBodyMarkerCollection(block)?.markers[first]
        if (marker) {
          pendingMarkers.push({ native, revision: { ...common, kind, blockId: block.id, markerId: marker.id } }); continue
        }
      }
      const removed = record(boundaries.get(id)?.deletedBodyMarker), markerSource = record(removed.source)
      if (kind === DocRevisionKind.Deletion && first !== undefined && first === last && Object.keys(markerSource).length
        && captured === (typeof markerSource.text === 'string' ? markerSource.text : '')) {
        validateDocumentNoteBodyMarkerSource(markerSource)
        pendingMarkers.push({ native, revision: { ...common, kind, markerId: string(removed.id) || `removed-body-marker:${id}`,
          source: markerSource, anchor: { blockId: block.id, offset: mapped.startOffset,
            noteReferenceCount: mapped.startNoteReferenceCount, bodyMarkerCount: first } } }); continue
      }
    }
    if (block && mapped && matchesOwner && kind === DocRevisionKind.Insertion && revision.scope === 'text' && refs.length === 1
      && ref.offsetEncoding === 'utf-16' && mapped.endNoteReferenceCount === mapped.startNoteReferenceCount + 1
      && mapped.startBodyMarkerCount === mapped.endBodyMarkerCount
      && captured === parsedDocumentTextProjection(block).sourceText.slice(Number(ref.start), Number(ref.end))) {
      const selected = partitionDocumentContentControlNoteRuns(block.runs, mapped).selected
      const runs = selected.filter(documentRunHasNoteReference), other = selected.filter(run => !documentRunHasNoteReference(run))
      const reference = runs.length === 1 && noteReferences.get(runs[0]!.id)
      if (reference && reference.block.id === block.id && !reference.linked && !runText(other) && canTrackDocumentInlineRuns(other, true)) {
        pendingNotes.push({ native, revision: { id, kind: 'insertion', noteKind: reference.kind, noteId: reference.note.id,
          blockId: block.id, referenceRunId: reference.run.id, author: string(revision.author) ?? '', date: string(revision.date) } })
        continue
      }
    }
    if (block && !block.metadata.nativeComplexInlineBreak && text !== undefined && revision.scope === 'text' && refs.length === 1 && matchesOwner
      && ref.offsetEncoding === 'utf-16' && typeof start === 'number' && typeof end === 'number' && start <= end
      && isDocumentTextBoundary(text, start) && isDocumentTextBoundary(text, end) && captured?.length) {
      const sourceAuthorId = structural.sourceAuthors.get(native) ?? string(boundaries.get(id)?.sourceAuthorId)
      const anchor = { id, blockId: block.id, author: string(revision.author) ?? '', date: string(revision.date),
        ...(sourceAuthorId === undefined ? {} : { sourceAuthorId }), ...mapped!, startOffset: start, endOffset: end }
      let visibleRuns: readonly InlineRun[] | undefined
      try { visibleRuns = documentNoteBodyRunsWithoutSourceMarker(target?.host?.kind === DocHostKind.Note ? target.host.noteKind : undefined, block.runs) }
      catch (error) { if (!(error instanceof RangeError)) throw error }
      if (kind === DocRevisionKind.Insertion && start < end && captured === text.slice(start, end)
        && mapped!.startNoteReferenceCount === mapped!.endNoteReferenceCount
        && mapped!.startBodyMarkerCount === mapped!.endBodyMarkerCount
        && visibleRuns && canTrackDocumentInlineRuns(partitionDocumentContentControlNoteRuns(visibleRuns, mapped!).selected, true)) {
        supported = { ...anchor, kind }
      } else if (kind === DocRevisionKind.Deletion && start === end && mapped!.startNoteReferenceCount === mapped!.endNoteReferenceCount
        && mapped!.startBodyMarkerCount === mapped!.endBodyMarkerCount) {
        const content = rows(revision.content), children = rows(record(content[0]).children)
        if (content.length === 1 && children.length && children.every(value => {
          const run = record(value)
          return run.type === 'text' && run.fieldInstruction === undefined && run.noteReference === undefined
        })) {
          const runs = structural.deletedRuns.get(native) ?? children.map((run, i) => normalizeRun(run, `${id}-removed-${i}`))
          if (runText(runs) === captured && canTrackDocumentInlineRuns(runs, true)) {
            supported = { ...anchor, kind, runs: runs.map(run => ({ ...run, text: documentRevisionInlineText(run.text) })) }
          }
        }
      }
    }
    if (!supported) { unresolved(id, revision, native); continue }
    const items = pending.get(supported.blockId) ?? []
    items.push({ revision: supported, native }); pending.set(supported.blockId, items)
  }
  const seen = new Set(structural.paragraphs.flatMap(change => [change.id, ...(change.kind === DocRevisionKind.Deletion ? change.children?.map(child => child.id) ?? [] : [])]))
  const storyProofs = new Map<string, unknown[]>()
  const addStoryProof = (blockId: string, native: unknown) => {
    const host = targets.get(blockId)?.host
    if (host?.kind !== DocHostKind.Story || !hasSource.has(blockId)) return
    const key = documentBlockHostId(host), proofs = storyProofs.get(key) ?? []
    const block = documentRevisionTargetBlock(model, targets.get(blockId)!)!
    proofs.push({ blockId, ownerRefs: rows(block.metadata.sourceRefs ?? record(block.metadata.source).sourceRefs), revision: native }); storyProofs.set(key, proofs)
  }
  for (const { host, ...proof } of structural.proofs) {
    const key = documentBlockHostId(host), proofs = storyProofs.get(key) ?? []
    proofs.push(proof); storyProofs.set(key, proofs)
  }
  for (const { change, proofs: source } of wholeTables) if (change.host) {
    const key = documentBlockHostId(change.host), proofs = storyProofs.get(key) ?? []
    proofs.push(...source); storyProofs.set(key, proofs)
  }
  for (const [native, { change, host, ownerRefs, sourceRow, cellTexts, cellRevisions, cellFormats, structureXml }] of tableRows) {
    if (seen.has(change.id)) { unresolved(change.id, record(native), native); continue }
    seen.add(change.id)
    ;(state.tableRows ??= []).push(change)
    if (host?.kind === DocHostKind.Story) {
      const key = documentBlockHostId(host), proofs = storyProofs.get(key) ?? []
      proofs.push({ blockId: change.tableId, ownerRefs, sourceRow, ...(cellTexts ? { cellTexts } : {}), ...(cellRevisions ? { cellRevisions } : {}),
        ...(cellFormats ? { cellFormats } : {}),
        ...(structureXml ? { structureXml } : {}),
        revision: { ...record(native), sourceAuthorId: change.sourceAuthorId } })
      storyProofs.set(key, proofs)
    }
  }
  for (const [native, { change, host, ownerRefs, sourceRow, sourceCell }] of tableFormats) {
    if (seen.has(change.id)) { unresolved(change.id, record(native), native); continue }
    seen.add(change.id)
    ;(state.tableFormats ??= []).push(change)
    if (host?.kind === DocHostKind.Story) {
      const key = documentBlockHostId(host), proofs = storyProofs.get(key) ?? []
      proofs.push({ blockId: change.tableId, ownerRefs, ...(sourceRow === undefined ? {} : { sourceRow }),
        ...(sourceCell === undefined ? {} : { sourceCell }), revision: { ...record(native), sourceAuthorId: change.sourceAuthorId } })
      storyProofs.set(key, proofs)
    }
  }
  const formatOwners = new Map<string, number>()
  for (const { block } of pendingFormats) formatOwners.set(block.id, (formatOwners.get(block.id) ?? 0) + 1)
  for (const { block, native, value } of pendingFormats) {
    if (seen.has(value.revision.id) || formatOwners.get(block.id) !== 1) { unresolved(value.revision.id, record(native), native); continue }
    seen.add(value.revision.id); (state.paragraphFormats ??= []).push(value.revision)
    block.metadata.source = value.source
    addStoryProof(block.id, { ...record(native), sourceAuthorId: value.revision.sourceAuthorId })
  }
  const insertedOwners = new Map<string, number>()
  const markerOwners = new Map<string, number>()
  for (const { revision } of pendingMarkers) markerOwners.set(revision.markerId, (markerOwners.get(revision.markerId) ?? 0) + 1)
  for (const { revision: change, native } of pendingMarkers) {
    if (seen.has(change.id) || markerOwners.get(change.markerId) !== 1) { unresolved(change.id, record(native), native); continue }
    seen.add(change.id); (state.bodyMarkers ??= []).push(change)
    if (change.kind === DocRevisionKind.Deletion) {
      const target = targets.get(change.anchor.blockId), block = target && documentRevisionTargetBlock(model, target)
      if (block && !documentNoteBodyMarkerCollection(block)) setDocumentNoteBodyMarkers(block, { version: 1, kind: change.noteKind, markers: [] })
      const note = documentNotesByKind(model, change.noteKind)?.[change.noteId]
      // The deleted symbol itself proves it was visible before deletion. The
      // explicit empty collection still keeps it absent from the final view.
      if (note) note.showBodyReference = true
    }
  }
  for (const { revision } of pendingNotes) insertedOwners.set(revision.referenceRunId, (insertedOwners.get(revision.referenceRunId) ?? 0) + 1)
  for (const { revision: change, native } of pendingNotes) {
    if (seen.has(change.id) || insertedOwners.get(change.referenceRunId) !== 1) {
      unresolved(change.id, record(native), native); continue
    }
    seen.add(change.id); (state.notes ??= []).push(change); addStoryProof(change.blockId, native)
  }
  for (const blockId of targets.keys()) {
    const entries = pending.get(blockId)
    if (!entries) continue
    const native = new Map(entries.map(entry => [entry.revision, entry.native]))
    const sorted = sortDocumentRevisions(entries.map(entry => entry.revision))
    // Nested run changes require a tree rather than overlapping flat ranges.
    let end = -1, prior: DocumentTrackedRevision | undefined
    const conflicts = new Set<DocumentTrackedRevision>()
    for (const change of sorted) {
      if (change.startOffset < end && prior) { conflicts.add(change); conflicts.add(prior) }
      if (change.kind === DocRevisionKind.Insertion && change.endOffset > end) { end = change.endOffset; prior = change }
    }
    for (const change of sorted) {
      if (conflicts.has(change) || seen.has(change.id)) unresolved(change.id, record(native.get(change)), native.get(change))
      else {
        seen.add(change.id); state.changes.push(change)
        addStoryProof(blockId, change.sourceAuthorId === undefined ? native.get(change) : { ...record(native.get(change)), sourceAuthorId: change.sourceAuthorId })
      }
    }
  }
  const noteDeletions = pendingNoteDeletions.filter(({ revision, native }) => {
    if (seen.has(revision.id)) { unresolved(revision.id, record(native), native); return false }
    seen.add(revision.id); return true
  })
  const pairedMoves = pairImportedDocumentNoteMoves(model, pendingNoteMoves, nativeMoveCounts, seen)
  for (const entry of pairedMoves.unsupported) unresolved(entry.id, record(entry.native), entry.native)
  for (const entry of pairedMoves.promoted) addStoryProof(entry.side === 'from' ? entry.origin.blockId : entry.reference.block.id, entry.native)
  if (pairedMoves.movements.length) state.noteMoves = pairedMoves.movements
  assertArchivedRowPictureOwners(model, state.tableRows ?? [], state.tableDeletions)
  setDocumentRevisionState(model, state)
  const rejected = new Set(applyImportedDeletedNotes(model, noteDeletions))
  for (const entry of noteDeletions) {
    if (rejected.has(entry)) unresolved(entry.revision.id, record(entry.native), entry.native)
    else addStoryProof(entry.revision.anchor.blockId, entry.native)
  }
  if (rejected.size) {
    const current = documentRevisionState(model)
    setDocumentRevisionState(model, { ...current, unresolved: [...new Set([...current.unresolved, ...state.unresolved])] })
  }
  // Import evidence survives accept/reject and subsequent edits. The writer
  // checks every source wrapper, owner, author, UTF-16 range and text before
  // replacing native XML; this is not a blanket "all changes mapped" flag.
  for (const { host } of documentStoredBlockHosts(model)) {
    const proofs = storyProofs.get(documentBlockHostId(host))
    if (!proofs?.length || host.kind !== DocHostKind.Story) continue
    const content = model.sectionHeaderFooters![host.sectionId]!.storyContent![host.story]!
    const owner = record(resolveDocumentStoredBlockHost(model, host).content.metadata?.officeStoryBlockSource)
    if (typeof owner.partName === 'string') content.metadata = { ...content.metadata,
      officeStoryRevisionSource: { version: 1, partName: owner.partName, revisions: proofs } }
  }
  if (source.protection !== undefined) setNativeDocumentReviewProtection(model, normalizeNativeDocumentReviewProtection(source.protection))
}
