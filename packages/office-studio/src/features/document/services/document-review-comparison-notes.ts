import type { DocumentModel, DocumentNote, InlineRun } from '../../../domain/model'
import { equivalentModelData } from '../../../platform/commands/model-equivalence'
import { documentBlockHostId, documentEditingBlockHost, documentStoredBlockHosts, type DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import { textTargets } from '../model/document-model'
import { documentRunHasNoteReference } from '../model/document-note-reference'
import { documentNoteReferenceRecords } from '../notes/document-note-references'
import type { DocumentTrackedRevision } from '../model/document-revisions'
import type { ComparisonParagraphPair } from './document-review-comparison-structure'
import { compareDocumentComparisonRuns, sameComparisonRuns } from './document-review-comparison-text'
import { documentComparisonNoteProperties } from './document-review-comparison-note-source'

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
  for (const kind of ['footnote', 'endnote'] as const) for (const [id, note] of Object.entries((kind === 'footnote' ? model.footnotes : model.endnotes) ?? {})) {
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
    if (record.host?.kind === 'note') {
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
  if (host.kind !== 'note') return ordinaryKey(host)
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

/** The parser already removed an annotated native note body mark from text;
 * its owner note writes the mark separately. Do not let that source-only flag
 * turn ordinary text beside the mark into an unsupported deletion payload. */
export function documentComparisonNoteBodyRuns(scope: DocumentModel, runs: readonly InlineRun[]): readonly InlineRun[] {
  const host = documentEditingBlockHost(scope)
  const groups = new Map<number, InlineRun[]>()
  for (const run of runs) {
    if (run.metadata?.noteBodyMarker == null) continue
    const source = run.metadata?.officeParsedRunSource
    if (!source || typeof source !== 'object' || Array.isArray(source) || Reflect.get(source, 'version') !== 1) throw unsupported()
    const index = Reflect.get(source, 'index')
    if (typeof index !== 'number' || !Number.isSafeInteger(index) || index < 0) throw unsupported()
    const group = groups.get(index) ?? []; group.push(run); groups.set(index, group)
  }
  return runs.map(run => {
    const marker = run.metadata?.noteBodyMarker
    if (marker === undefined || marker === null) return run
    if (host?.kind !== 'note' || !marker || typeof marker !== 'object' || Array.isArray(marker)
      || Reflect.get(marker, 'version') !== 1 || Reflect.get(marker, 'kind') !== host.noteKind
      || typeof Reflect.get(marker, 'text') !== 'string' || Reflect.get(marker, 'text').length > 4096
      || Reflect.get(marker, 'id') !== undefined && (typeof Reflect.get(marker, 'id') !== 'string' || !Reflect.get(marker, 'id').trim())) throw unsupported()
    const index = (run.metadata!.officeParsedRunSource as { index: number }).index
    const group = groups.get(index)!
    if (group.some(candidate => !equivalentModelData(candidate.metadata?.noteBodyMarker, marker))) throw unsupported()
    const removed = group[0]!.metadata?.officeNoteBodyMarkerSource
    if (!removed || typeof removed !== 'object' || Array.isArray(removed) || Reflect.get(removed, 'version') !== 1
      || Reflect.get(removed, 'text') !== Reflect.get(marker, 'text') || Reflect.get(removed, 'length') !== Reflect.get(marker, 'text').length
      || Reflect.get(removed, 'id') !== Reflect.get(marker, 'id')
      || group.slice(1).some(candidate => candidate.metadata?.officeNoteBodyMarkerSource !== undefined
        && !equivalentModelData(candidate.metadata.officeNoteBodyMarkerSource, removed))) throw unsupported()
    const { noteBodyMarker: _marker, ...metadata } = run.metadata ?? {}
    return { ...run, metadata }
  })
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

interface NoteTextInterval { runs: InlineRun[]; start: number; end: number; rank: number; anchor?: InlineRun }
function intervals(model: DocumentModel, runs: readonly InlineRun[]): NoteTextInterval[] {
  const references = scopeReferences.get(model), result: NoteTextInterval[] = []
  let current: NoteTextInterval = { runs: [], start: 0, end: 0, rank: 0 }
  for (const run of runs) {
    if (references?.has(run.id)) {
      current.anchor = run; result.push(current)
      const start = current.end + run.text.length
      current = { runs: [], start, end: start, rank: current.rank + 1 }
    } else { current.runs.push(run); current.end += run.text.length }
  }
  result.push(current)
  return result
}

export function compareDocumentComparisonNoteRuns(left: DocumentModel, right: DocumentModel, beforeRuns: readonly InlineRun[],
  afterRuns: readonly InlineRun[], oldChanges: DocumentTrackedRevision[], sourceChanges: DocumentTrackedRevision[], blockId: string,
  options: Parameters<typeof compareDocumentComparisonRuns>[5]): ReturnType<typeof compareDocumentComparisonRuns> {
  const a = intervals(left, beforeRuns), b = intervals(right, afterRuns)
  if (a.length !== b.length) throw unsupported()
  const partition = (parts: readonly NoteTextInterval[], changes: readonly DocumentTrackedRevision[]) => {
    const groups: DocumentTrackedRevision[][] = parts.map(() => [])
    for (const change of changes) {
      const candidates = parts.flatMap((part, index) => change.startOffset >= part.start && change.endOffset <= part.end
        && (change.startNoteReferenceCount === undefined || change.startNoteReferenceCount === part.rank)
        && (change.endNoteReferenceCount === undefined || change.endNoteReferenceCount === part.rank) ? [index] : [])
      // Older snapshots can infer a nonempty range's side; an ambiguous point
      // must supply the rank rather than silently choosing a different note.
      const index = candidates.length === 1 ? candidates[0]! : -1
      if (index < 0) throw new Error('待定修订跨越注释引用，未应用比较。')
      const part = parts[index]!
      groups[index]!.push({ ...change, startOffset: change.startOffset - part.start, endOffset: change.endOffset - part.start,
        startNoteReferenceCount: 0, endNoteReferenceCount: 0 })
    }
    return groups
  }
  const old = partition(a, oldChanges), source = partition(b, sourceChanges)
  const runs: InlineRun[] = [], changes: DocumentTrackedRevision[] = []
  let offset = 0
  for (let index = 0; index < a.length; index++) {
    const part = a[index]!, incoming = b[index]!
    const output = compareDocumentComparisonRuns(part.runs, incoming.runs, old[index]!, source[index]!, blockId, options)
    for (const change of output.changes) changes.push({ ...change, startOffset: change.startOffset + offset, endOffset: change.endOffset + offset,
      startNoteReferenceCount: part.rank, endNoteReferenceCount: part.rank })
    for (const run of output.runs) { runs.push(run); offset += run.text.length }
    if (part.anchor) { runs.push(part.anchor); offset += part.anchor.text.length }
  }
  return { runs, changes }
}
