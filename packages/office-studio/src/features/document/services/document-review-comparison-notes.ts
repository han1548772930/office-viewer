import { DOCUMENT_NOTE_KINDS, DocHostKind, DocRevisionKind, documentNotesByKind } from '../../../domain/document-kinds'
import type { DocumentBlock, DocumentModel, DocumentNote, InlineRun } from '../../../domain/model'
import { equivalentModelData } from '../../../platform/commands/model-equivalence'
import { documentBlockHostId, documentEditingBlockHost, documentStoredBlockHosts, type DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import { documentId, runText, textTargets } from '../model/document-model'
import { documentNoteBodyRunsWithoutSourceMarker } from '../model/document-note-body-marker-runs'
import { documentRunHasNoteReference } from '../model/document-note-reference'
import { documentNoteReferenceRecords } from '../notes/document-note-references'
import { splitDocumentRevisionsAtBodyMarkers, type DocumentTrackedRevision } from '../model/document-revisions'
import type { ComparisonParagraphPair } from './document-review-comparison-structure'
import { compareDocumentComparisonRuns, sameComparisonRuns } from './document-review-comparison-text'
import { documentComparisonNoteProperties } from './document-review-comparison-note-source'
import { partitionDocumentContentControlNoteRuns } from '../model/content-control-note-boundary'
import { documentNoteBodyMarkerCollection, type DocumentNoteBodyMarker, type DocumentNoteBodyMarkerCollection } from '../model/document-note-body-marker'
import { documentNoteRevisionReference, type DocumentNoteInsertionRevision } from '../model/document-note-revisions'
import { assertDocumentPermission, type DocumentPermissionContext } from '../permissions/document-permissions'
import { documentNotePermissionTargets } from '../permissions/document-note-permissions'

export function compareDocumentNoteInsertions(left: DocumentModel, right: DocumentModel, originals: readonly DocumentNoteInsertionRevision[],
  incoming: readonly DocumentNoteInsertionRevision[], leftReferences: NoteReferences, rightReferences: NoteReferences,
  combine: boolean, permission: DocumentPermissionContext): DocumentNoteInsertionRevision[] {
  const destination = new Map([...leftReferences.notes.values()].map(note => [note.key, note]))
  const result = combine ? [...originals] : []
  const authorize = (kind: 'footnote' | 'endnote', id: string) => {
    const targets = documentNotePermissionTargets(left, kind, id)
    assertDocumentPermission(left.permissionRules ?? [], permission, 'view', targets)
    assertDocumentPermission(left.permissionRules ?? [], permission, 'edit', targets)
  }
  for (const change of originals) { documentNoteRevisionReference(left, change); if (!combine) authorize(change.noteKind, change.noteId) }
  if (!combine) return result
  const references = documentNoteReferenceRecords(left)
  for (const change of incoming) {
    documentNoteRevisionReference(right, change)
    const source = rightReferences.notes.get(rawNoteKey(change.noteKind, change.noteId)), target = source && destination.get(source.key)
    const reference = target && references.find(reference => reference.kind === target.kind && reference.note.id === target.note.id)
    if (!reference) throw unsupported()
    const existing = result.find(item => item.noteKind === reference.kind && item.noteId === reference.note.id)
    if (existing) {
      if (existing.author !== change.author || existing.authorId !== change.authorId || existing.date !== change.date) {
        throw new Error('同一注释插入修订的作者来源冲突，未应用合并。')
      }
      continue
    }
    authorize(reference.kind, reference.note.id)
    result.push({ ...change, id: documentId('revision'), noteKind: reference.kind, noteId: reference.note.id,
      blockId: reference.block.id, referenceRunId: reference.run.id })
  }
  return result
}

interface NoteIdentity { kind: 'footnote' | 'endnote'; note: DocumentNote; key: string }
interface NoteReferences { notes: Map<string, NoteIdentity>; runs: Map<string, string> }
const scopeReferences = new WeakMap<DocumentModel, ReadonlyMap<string, string>>()
const rawNoteKey = (kind: string, id: string) => JSON.stringify([kind, id])
const unsupported = () => new Error('注释引用、编号或对应正文无法可靠配对，未应用比较。')

/** ONLYOFFICE 9.4 sdkjs/word/sdk-all.js:12917 put records paired note owners
 * from matched reference nodes; :12925 igj compares each pair's contents.
 * Adaptation keeps destination IDs and uses stored host/paragraph/reference
 * order, rather than assuming unrelated files assigned the same note IDs. */
export function documentComparisonNoteReferences(model: DocumentModel,
  hostKey: (host: DocumentAuxiliaryBlockHost) => string): NoteReferences {
  const notes = new Map<string, NoteIdentity>()
  for (const kind of DOCUMENT_NOTE_KINDS) for (const [id, note] of Object.entries((documentNotesByKind(model, kind)) ?? {})) {
    if (notes.size >= 1000 || note.id !== id) throw unsupported()
    notes.set(rawNoteKey(kind, id), { kind, note, key: '' })
  }
  if (!notes.size) return { notes, runs: new Map() }
  const records = documentNoteReferenceRecords(model), byNote = new Map(records.map(record => [rawNoteKey(record.kind, record.note.id), record]))
  const orders = new Map<string, Map<string, number>>()
  for (const entry of [{ blocks: model.blocks, host: undefined }, ...documentStoredBlockHosts(model)]) {
    orders.set(entry.host ? documentBlockHostId(entry.host) : 'body', new Map(textTargets({ blocks: entry.blocks })
      .map((target, index) => [target.cellBlockId ?? target.blockId, index])))
  }
  const localOrders = new Map<string, number>()
  const inBlock = new Map<string, typeof records>()
  for (const record of records) { const group = inBlock.get(record.block.id) ?? []; group.push(record); inBlock.set(record.block.id, group) }
  for (const group of inBlock.values()) group.sort((a, b) => a.runIndex - b.runIndex).forEach((record, index) => localOrders.set(record.run.id, index))
  const resolve = (identity: NoteIdentity, chain = new Set<string>()): string => {
    if (identity.key) return identity.key
    const own = rawNoteKey(identity.kind, identity.note.id), record = byNote.get(own)
    if (!record) return identity.key = JSON.stringify(['unreferenced-note', identity.kind, identity.note.id])
    if (chain.size > 64 || chain.has(own)) throw unsupported()
    chain.add(own)
    let parent: string
    if (record.host?.kind === DocHostKind.Note) {
      const owner = notes.get(rawNoteKey(record.host.noteKind, record.host.noteId))
      if (!owner) throw unsupported()
      parent = resolve(owner, chain)
    } else parent = record.host ? hostKey(record.host) : 'body'
    const block = orders.get(record.host ? documentBlockHostId(record.host) : 'body')?.get(record.block.id)
    if (block === undefined) throw unsupported()
    identity.key = `referenced-note:${parent.length}:${parent}:${block}:${localOrders.get(record.run.id)}:${identity.kind}`
    chain.delete(own)
    return identity.key
  }
  for (const identity of notes.values()) resolve(identity)
  return { notes, runs: new Map(records.map(record => [record.run.id, notes.get(rawNoteKey(record.kind, record.note.id))!.key])) }
}

export function documentComparisonNoteHostKey(host: DocumentAuxiliaryBlockHost, references: NoteReferences,
  ordinaryKey: (host: DocumentAuxiliaryBlockHost) => string): string {
  if (host.kind !== DocHostKind.Note) return ordinaryKey(host)
  const identity = references.notes.get(rawNoteKey(host.noteKind, host.noteId))
  if (!identity) throw unsupported()
  return identity.key
}

export function assertDocumentComparisonNotePairs(left: NoteReferences, right: NoteReferences): void {
  const incoming = new Map([...right.notes.values()].map(note => [note.key, note]))
  if (left.notes.size !== incoming.size) throw unsupported()
  for (const note of left.notes.values()) {
    const other = incoming.get(note.key)
    if (!other || !equivalentModelData(documentComparisonNoteProperties(note.note, note.kind), documentComparisonNoteProperties(other.note, other.kind))) throw unsupported()
  }
}

export function registerDocumentComparisonNoteScope(scope: DocumentModel, references: NoteReferences): void {
  scopeReferences.set(scope, references.runs)
}

export function documentComparisonRunsWithoutMatchedNotes(scope: DocumentModel, runs: readonly InlineRun[]): InlineRun[] {
  const references = scopeReferences.get(scope)
  return runs.map(run => {
    if (!references?.has(run.id)) return run
    const { note: _note, noteReference: _reference, footnoteId: _footnote, endnoteId: _endnote, ...metadata } = run.metadata ?? {}
    return { ...run, text: '', metadata }
  })
}

export function documentComparisonNoteBodyRuns(scope: DocumentModel, runs: readonly InlineRun[]): readonly InlineRun[] {
  const host = documentEditingBlockHost(scope)
  return documentNoteBodyRunsWithoutSourceMarker(host?.kind === DocHostKind.Note ? host.noteKind : undefined, runs)
}

/** Pair the structural references before diffing their intervening text. An
 * anchor cannot be represented as a plain text insertion/deletion. */
export function documentComparisonPairedNoteParagraphs(left: DocumentModel, right: DocumentModel, pairs: readonly ComparisonParagraphPair[]): Set<string> {
  const originals = scopeReferences.get(left), incoming = scopeReferences.get(right), stable = new Set<string>()
  const identities = (runs: readonly InlineRun[], mapping?: ReadonlyMap<string, string>) => {
    return runs.flatMap(run => {
      const key = mapping?.get(run.id)
      if (!key && (documentRunHasNoteReference(run) || run.metadata?.footnoteId || run.metadata?.endnoteId)) throw unsupported()
      return key ? [{ key, run }] : []
    })
  }
  for (const { block, revised } of pairs) {
    const a = identities(block.runs, originals), b = identities(revised.runs, incoming)
    if (!a.length && !b.length) continue
    if (a.length !== b.length || a.some((anchor, index) => anchor.key !== b[index]!.key || !sameComparisonRuns([anchor.run], [b[index]!.run]))) throw unsupported()
    stable.add(block.id); stable.add(revised.id)
  }
  return stable
}

interface NoteTextInterval { runs: InlineRun[]; start: number; end: number; rank: number; bodyRank: number; anchor?: InlineRun; marker?: DocumentNoteBodyMarker }
function intervals(model: DocumentModel, block: DocumentBlock, runs: readonly InlineRun[]): NoteTextInterval[] {
  const references = scopeReferences.get(model), result: NoteTextInterval[] = []
  const boundaries: Array<{ offset: number; end: number; rank: number; anchor?: InlineRun; marker?: DocumentNoteBodyMarker }> = []
  let offset = 0, rank = 0
  for (const run of runs) {
    if (references?.has(run.id)) boundaries.push({ offset, end: offset + run.text.length, rank: rank++, anchor: run })
    offset += run.text.length
  }
  for (const marker of documentNoteBodyMarkerCollection(block)?.markers ?? []) boundaries.push({ offset: marker.offset, end: marker.offset, rank: marker.noteReferenceCount, marker })
  boundaries.sort((a, b) => a.offset - b.offset || a.rank - b.rank || Number(!!a.anchor) - Number(!!b.anchor))
  let start = 0, currentRank = 0, bodyRank = 0, remaining = [...runs]
  for (const boundary of boundaries) {
    if (boundary.rank !== currentRank) throw unsupported()
    const split = partitionDocumentContentControlNoteRuns(remaining, { startOffset: 0, endOffset: boundary.offset - start,
      startNoteReferenceCount: 0, endNoteReferenceCount: 0 })
    result.push({ runs: split.selected, start, end: boundary.offset, rank: currentRank, bodyRank, anchor: boundary.anchor, marker: boundary.marker })
    remaining = split.after
    if (boundary.anchor) {
      const index = remaining.findIndex(run => run.id === boundary.anchor!.id)
      if (index < 0 || remaining.slice(0, index).some(run => run.text || documentRunHasNoteReference(run))) throw unsupported()
      result.at(-1)!.runs.push(...remaining.slice(0, index))
      remaining = remaining.slice(index + 1); currentRank++
    } else bodyRank++
    start = boundary.end
  }
  result.push({ runs: remaining, start, end: runText(runs).length, rank: currentRank, bodyRank })
  return result
}

export function compareDocumentComparisonNoteRuns(left: DocumentModel, right: DocumentModel, beforeRuns: readonly InlineRun[],
  afterRuns: readonly InlineRun[], oldChanges: DocumentTrackedRevision[], sourceChanges: DocumentTrackedRevision[], blockId: string,
  options: Parameters<typeof compareDocumentComparisonRuns>[5], beforeBlock: DocumentBlock, afterBlock: DocumentBlock):
  ReturnType<typeof compareDocumentComparisonRuns> & { bodyMarkers?: DocumentNoteBodyMarkerCollection } {
  const a = intervals(left, beforeBlock, beforeRuns), b = intervals(right, afterBlock, afterRuns)
  if (a.length !== b.length || a.some((part, index) => !!part.marker !== !!b[index]!.marker || !!part.anchor !== !!b[index]!.anchor
    || part.rank !== b[index]!.rank || part.bodyRank !== b[index]!.bodyRank)) throw unsupported()
  const partition = (parts: readonly NoteTextInterval[], changes: readonly DocumentTrackedRevision[]) => {
    const groups: DocumentTrackedRevision[][] = parts.map(() => [])
    for (const change of changes) {
      const candidates = parts.flatMap((part, index) => change.startOffset >= part.start && change.endOffset <= part.end
        && (change.startNoteReferenceCount === undefined || change.startNoteReferenceCount === part.rank)
        && (change.endNoteReferenceCount === undefined || change.endNoteReferenceCount === part.rank)
        && (change.startBodyMarkerCount === undefined || change.startBodyMarkerCount === part.bodyRank)
        && (change.endBodyMarkerCount === undefined || change.endBodyMarkerCount === part.bodyRank) ? [index] : [])
      // Older snapshots can infer a nonempty range's side; an ambiguous point
      // must supply the rank rather than silently choosing a different note.
      const index = candidates.length === 1 ? candidates[0]! : candidates.length > 1 && change.kind === DocRevisionKind.Deletion
        && change.startBodyMarkerCount === undefined && candidates.every(index => parts[index]!.rank === parts[candidates[0]!]!.rank) ? candidates.at(-1)! : -1
      if (index < 0) throw new Error('待定修订跨越注释引用，未应用比较。')
      const part = parts[index]!
      groups[index]!.push({ ...change, startOffset: change.startOffset - part.start, endOffset: change.endOffset - part.start,
        startNoteReferenceCount: 0, endNoteReferenceCount: 0, startBodyMarkerCount: 0, endBodyMarkerCount: 0 })
    }
    return groups
  }
  const old = partition(a, splitDocumentRevisionsAtBodyMarkers(beforeBlock, oldChanges))
  const source = partition(b, splitDocumentRevisionsAtBodyMarkers(afterBlock, sourceChanges))
  const runs: InlineRun[] = [], changes: DocumentTrackedRevision[] = []
  const collection = documentNoteBodyMarkerCollection(beforeBlock)
  const bodyMarkers: DocumentNoteBodyMarkerCollection | undefined = collection ? { ...collection, markers: [] } : undefined
  let offset = 0
  for (let index = 0; index < a.length; index++) {
    const part = a[index]!, incoming = b[index]!
    const output = compareDocumentComparisonRuns(part.runs, incoming.runs, old[index]!, source[index]!, blockId, options)
    for (const change of output.changes) changes.push({ ...change, startOffset: change.startOffset + offset, endOffset: change.endOffset + offset,
      startNoteReferenceCount: part.rank, endNoteReferenceCount: part.rank,
      ...(collection ? { startBodyMarkerCount: part.bodyRank, endBodyMarkerCount: part.bodyRank } : {}) })
    for (const run of output.runs) { runs.push(run); offset += run.text.length }
    if (part.anchor) { runs.push(part.anchor); offset += part.anchor.text.length }
    if (part.marker) bodyMarkers!.markers.push({ ...part.marker, offset, noteReferenceCount: part.rank })
  }
  return { runs, changes, bodyMarkers }
}
