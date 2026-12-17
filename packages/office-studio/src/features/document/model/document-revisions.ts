import { DocHostKind, DocRevisionKind, isDocumentRevisionKind } from '../../../domain/document-kinds'
import { assertArchivedRowPictureOwners } from './document-table-row-revisions'
import type { DocumentBlock, DocumentModel } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { equivalentModelData } from '../../../platform/commands/model-equivalence'
import { compareOfficeHistoryText } from '../../history/office-history-text'
import { documentBlockHostId, documentEditingBlockHost, documentStoredBlockHosts, sameDocumentBlockHost, type DocumentAuxiliaryBlockHost } from './document-block-host'
import { blockAtPoint, documentId, findDocumentBlock, runText, sliceRuns, textTargets, type DocumentRun, type TextTarget } from './document-model'
import { assertPendingParagraphRevisionsSurviveEdit, validateDeletedParagraphRevisionChildren, type DocumentParagraphRevision } from './document-paragraph-revisions'
import { isDocumentTextBoundary } from './document-story'
import { assertDocumentReviewProtectionCandidateSettings, DOCUMENT_REVIEW_ONLY_ERROR, isDocumentReviewOnly,
  noteDocumentReviewProtectionReconciled, restrictedDocumentMutationKind, nativeDocumentReviewProtection } from './document-review-protection'
import { assertProtectedDocumentContent, assertProtectedDocumentRunSurface } from './document-review-protected-content'
import { compareDocumentNoteBoundaries, documentNoteReferenceOffsetsAfterTextEdit, type DocumentNoteEditRanks } from './document-note-boundary-edit'
import { assertDocumentNoteReferenceBoundaryRank, documentNoteReferenceOffsets, type DocumentNoteReferenceOffset } from './document-note-boundary'
import { partitionDocumentContentControlNoteRuns } from './content-control-note-boundary'
import { documentNoteBodyMarkerBoundaryCount, documentNoteBodyMarkerCollection, type DocumentNoteBodyMarker } from './document-note-body-marker'
import { documentNoteRevisionDescendants, reconcileDocumentNoteInsertions, type DocumentNoteInsertionRevision } from './document-note-revisions'
import { consumeDocumentNoteInsertionCancellation, consumeDocumentNoteReviewProof, transferDocumentNoteReviewProof } from './document-note-review-proof'
import { compareDocumentBodyMarkerAnchors, reconcileDocumentBodyMarkerRevisions, type DocumentBodyMarkerRevision } from './document-body-marker-revisions'
import { captureDocumentNoteDeletions, type DocumentNoteDeletionRevision } from './document-note-deletions'
import { documentNoteMovementReference, takeDocumentNoteMovement, transferDocumentNoteMovement, type DocumentNoteMovementRevision } from './document-note-movements'
import { documentNoteReferenceRecords } from '../notes/document-note-references'
import { mapDocumentRevisionBlockBoundary, type DocumentRevisionBlockBoundaryEdit } from './document-revision-block-boundaries'
import { documentNoteRevisionArchivedBlock, documentNoteRevisionArchiveOwners } from './document-note-revision-archives'
import { replayDocumentRevisionBoundaryJournal } from './document-revision-journal'
import { captureTrackedDocumentParagraphRemovals } from './document-tracked-paragraph-removals'
import { documentTableRowRevisionOwner, supportsDocumentTableRowInsertionRevision, validateDocumentArchivedTableRow, validateDocumentArchivedTableRevisions,
  type DocumentTableRowRevision } from './document-table-row-revisions'
import { reconcileTrackedDocumentTableRows, type DocumentTableRowEdit } from './document-tracked-table-rows'
import { captureTrackedDocumentDeletedTables, documentDeletedTableLocation, documentDeletedTableRowMarkId, validateDocumentDeletedTableRevision,
  type DocumentDeletedTableRevision } from './document-deleted-tables'
import { documentTableFormatKey, reconcileTrackedDocumentTableFormats, validateDocumentTableFormatRevision, type DocumentTableFormatRevision } from './document-table-format-revisions'
import { documentParagraphFormat, supportsDocumentParagraphFormatRevision, reconcileDocumentParagraphFormats, validateDocumentParagraphFormatRevision, type DocumentParagraphFormatRevision } from './document-paragraph-format-revisions'

interface DocumentRevisionAnchor {
  id: string
  blockId: string
  author: string
  authorId?: string
  /** Original ONLYOFFICE author provenance, separate from the application identity. */
  sourceAuthorId?: string
  date?: string
  /** UTF-16 offsets in the current text. Deleted text has a zero-width anchor. */
  startOffset: number
  endOffset: number
  /** Cumulative paragraph reference ranks distinguish either side of an empty note. */
  startNoteReferenceCount?: number
  endNoteReferenceCount?: number
  /** Independent note-body decorations also have two sides at one text point. */
  startBodyMarkerCount?: number
  endBodyMarkerCount?: number
}
export type DocumentTrackedRevision = DocumentRevisionAnchor & (
  | { kind: 'insertion'; runs?: never }
  | { kind: 'deletion'; runs: DocumentRun[] }
)
export interface DocumentUnresolvedNativeRevision {
  id: string
  kind: string
  scope: string
  blockIds: string[]
  /** Native data retained in snapshots while its editing/writing semantics are unsupported. */
  source: unknown
}
export interface DocumentRevisionState {
  version: 1
  tracking: boolean
  changes: DocumentTrackedRevision[]
  /** Whole paragraphs are structural. Archived child offsets belong to the retained block. */
  paragraphs?: DocumentParagraphRevision[]
  paragraphFormats?: DocumentParagraphFormatRevision[]
  tableRows?: DocumentTableRowRevision[]
  tableDeletions?: DocumentDeletedTableRevision[]
  tableFormats?: DocumentTableFormatRevision[]
  notes?: DocumentNoteInsertionRevision[]
  noteDeletions?: DocumentNoteDeletionRevision[]
  noteMoves?: DocumentNoteMovementRevision[]
  bodyMarkers?: DocumentBodyMarkerRevision[]
  unresolved: DocumentUnresolvedNativeRevision[]
}
export interface DocumentRevisionActor { userId: string; author?: string; date?: string; trackingOverride?: boolean }
interface TextEdit {
  beforeStart: number; beforeEnd: number; afterStart: number; afterEnd: number
  startNoteReferenceCount?: number; endNoteReferenceCount?: number
  afterEndNoteReferenceCount?: number
  startBodyMarkerCount?: number; endBodyMarkerCount?: number
  afterEndBodyMarkerCount?: number
}
export interface DocumentRevisionFieldCacheEdit {
  /** Coordinates in the field's source paragraphs immediately before this replacement. */
  paragraphs: ReadonlyArray<{ blockId: string; offset: number }>
  /** Present when the generated result splits into multiple destination paragraphs. */
  resultParagraphs?: ReadonlyArray<{ blockId: string; offset: number; length: number }>
  start: number
  end: number
  resultLength: number
}
export interface DocumentRevisionTextEditHint {
  start: number
  end: number
  text: string
  /** Missing runs identify a derived field/binding cache refresh. */
  beforeRuns?: readonly DocumentRun[]
  trackableInsertion?: boolean
  sourceNoteRanks?: DocumentNoteEditRanks
  afterNoteReferences?: readonly DocumentNoteReferenceOffset[]
  sourceBodyMarkerCounts?: { start: number; end: number }
  bodyMarkerTotals?: { before: number; after: number }
  /** Explicit symbol mutations carry their actual destination identities. */
  afterBodyMarkers?: readonly DocumentNoteBodyMarker[]
  bodyMarkerKind?: 'footnote' | 'endnote'
}

const changeLimit = 20_000
const removedTextLimit = 2_000_000
const trackedEditHints = new WeakMap<DocumentModel, Map<string, DocumentRevisionTextEditHint[]>>()
export type DocumentRevisionBoundaryEdit = { kind: 'text'; blockId: string; edit: DocumentRevisionTextEditHint }
  | { kind: 'blocks'; edit: DocumentRevisionBlockBoundaryEdit }
const trackedBoundaryEdits = new WeakMap<DocumentModel, DocumentRevisionBoundaryEdit[]>()
const trackedTableRowEdits = new WeakMap<DocumentModel, DocumentTableRowEdit[]>()
const trackedTableFormats = new WeakMap<DocumentModel, string[]>()
const decidedCandidates = new WeakSet<DocumentModel>()
const fieldCacheBases = new WeakMap<DocumentModel, DocumentModel>()
const candidateTrackingOverrides = new WeakMap<DocumentModel, boolean>()

export function documentRevisionState(model: Pick<DocumentModel, 'metadata'>): DocumentRevisionState {
  const state = model.metadata?.documentRevisions as DocumentRevisionState | undefined
  if (state === undefined) return { version: 1, tracking: false, changes: [], unresolved: [] }
  if (state.version !== 1 || typeof state.tracking !== 'boolean' || !Array.isArray(state.changes) || !Array.isArray(state.unresolved)
    || state.paragraphs !== undefined && !Array.isArray(state.paragraphs) || state.notes !== undefined && !Array.isArray(state.notes)
    || state.bodyMarkers !== undefined && !Array.isArray(state.bodyMarkers)
    || state.paragraphFormats !== undefined && !Array.isArray(state.paragraphFormats)
    || state.tableRows !== undefined && !Array.isArray(state.tableRows)
    || state.tableDeletions !== undefined && !Array.isArray(state.tableDeletions)
    || state.tableFormats !== undefined && !Array.isArray(state.tableFormats)
    || state.noteDeletions !== undefined && !Array.isArray(state.noteDeletions) || state.noteMoves !== undefined && !Array.isArray(state.noteMoves)) {
    throw new TypeError('文档修订状态无效。')
  }
  validateDocumentParagraphRevisionArchives(state)
  const formatIds = new Set<string>(), formatBlocks = new Set<string>()
  const otherIds = new Set([state.changes, state.paragraphs, state.notes, state.noteDeletions, state.noteMoves, state.bodyMarkers, state.unresolved]
    .flatMap(items => items?.map(change => change.id) ?? []))
  for (const change of state.paragraphs ?? []) if (change.kind === DocRevisionKind.Deletion) {
    for (const child of change.children ?? []) otherIds.add(child.id)
  }
  for (const change of state.paragraphFormats ?? []) {
    validateDocumentParagraphFormatRevision(change)
    if (formatIds.has(change.id) || formatBlocks.has(change.blockId) || otherIds.has(change.id)) throw new TypeError('段落格式修订身份或宿主重复。')
    formatIds.add(change.id); formatBlocks.add(change.blockId)
  }
  const rowOwners = new Set<string>()
  for (const change of state.tableRows ?? []) {
    if (!change?.id || !isDocumentRevisionKind(change.kind) || !change.tableId || !change.rowId || typeof change.author !== 'string'
      || change.kind === DocRevisionKind.Deletion && (change.row?.id !== change.rowId || !Array.isArray(change.row.cells)
        || change.continuations !== undefined && (!Array.isArray(change.continuations) || change.continuations.length > 512)
        || change.mergeRestarts !== undefined && (!Array.isArray(change.mergeRestarts) || change.mergeRestarts.length > 512
          || change.mergeRestarts.some(id => typeof id !== 'string' || !id))
        || typeof change.header !== 'boolean' || change.beforeRowId !== null && (typeof change.beforeRowId !== 'string' || !change.beforeRowId
          || change.beforeRowId === change.rowId))
      || otherIds.has(change.id) || formatIds.has(change.id)) throw new TypeError('表格行修订的身份或内容无效。')
    const owner = JSON.stringify([change.tableId, change.rowId])
    if (rowOwners.has(owner)) throw new TypeError('表格行修订的宿主重复。')
    rowOwners.add(owner); otherIds.add(change.id)
  }
  const tableFormats = new Set<string>()
  for (const change of state.tableFormats ?? []) {
    validateDocumentTableFormatRevision(change)
    const owner = documentTableFormatKey(change)
    if (tableFormats.has(owner) || otherIds.has(change.id) || formatIds.has(change.id)) throw new TypeError('表格属性修订身份或宿主重复。')
    tableFormats.add(owner); otherIds.add(change.id)
  }
  const deletedTables = new Set<string>()
  for (const change of state.tableDeletions ?? []) {
    validateDocumentDeletedTableRevision(change)
    if (otherIds.has(change.id) || formatIds.has(change.id) || deletedTables.has(change.block.id)
      || state.tableRows?.some(row => row.tableId === change.block.id) || state.tableFormats?.some(format => format.tableId === change.block.id)) {
      throw new RangeError('整表修订与当前表格行或其他修订的身份冲突。')
    }
    deletedTables.add(change.block.id); otherIds.add(change.id)
    const nested = [...change.rows.map(row => documentDeletedTableRowMarkId(change, row)), ...(change.changes ?? []).map(item => item.id),
      ...(change.paragraphFormats ?? []).map(item => item.id)]
    for (const id of nested) {
      if (otherIds.has(id) || formatIds.has(id)) throw new RangeError('整表归档的行或内容修订身份已被使用。')
      otherIds.add(id)
    }
  }
  return state
}

function validateDocumentParagraphRevisionArchives(state: DocumentRevisionState): void {
  const hasChildren = (change: DocumentParagraphRevision | DocumentTableRowRevision) => change.kind === DocRevisionKind.Deletion && change.children !== undefined
  if (!state.paragraphs?.some(hasChildren) && !state.tableRows?.some(change => hasChildren(change)
    || change.kind === DocRevisionKind.Deletion && change.paragraphFormats !== undefined)) return
  const ids = new Set([state.changes, state.paragraphs, state.paragraphFormats, state.tableRows, state.tableFormats, state.notes, state.noteDeletions,
    state.noteMoves, state.bodyMarkers, state.unresolved].flatMap(items => items?.map(change => change.id) ?? []))
  const liveOwners = new Set(state.changes.map(change => change.blockId))
  for (const paragraph of state.paragraphs ?? []) if (paragraph.kind === DocRevisionKind.Deletion && paragraph.children !== undefined) {
    validateDeletedParagraphRevisionChildren(paragraph)
    if (liveOwners.has(paragraph.block.id)) throw new TypeError('归档段落不能拥有活动文字修订。')
    for (const child of paragraph.children) {
      if (ids.has(child.id)) throw new TypeError('归档段落的文字修订身份重复。')
      ids.add(child.id)
    }
  }
  const liveFormats = new Set(state.paragraphFormats?.map(change => change.blockId))
  for (const row of state.tableRows ?? []) if (row.kind === DocRevisionKind.Deletion) validateDocumentArchivedTableRevisions(row, ids, liveOwners, liveFormats)
}

export function documentPendingRevisionCount(state: DocumentRevisionState): number {
  const ownCount = (value: Pick<DocumentRevisionState, 'changes' | 'paragraphs' | 'paragraphFormats' | 'tableRows' | 'tableDeletions' | 'tableFormats' | 'notes' | 'noteDeletions' | 'noteMoves' | 'bodyMarkers'>) =>
    value.changes.length + (value.paragraphs?.length ?? 0) + (value.notes?.length ?? 0) + (value.noteDeletions?.length ?? 0)
      + (value.noteMoves?.length ?? 0) + (value.bodyMarkers?.length ?? 0) + (value.paragraphFormats?.length ?? 0)
      + (value.paragraphs?.reduce((count, change) => count + (change.kind === DocRevisionKind.Deletion ? change.children?.length ?? 0 : 0), 0) ?? 0)
      + (value.tableRows?.reduce((count, change) => count + 1 + (change.kind === DocRevisionKind.Deletion
        ? (change.children?.length ?? 0) + (change.paragraphFormats?.length ?? 0) : 0), 0) ?? 0)
      + (value.tableFormats?.length ?? 0)
      + (value.tableDeletions?.reduce((count, change) => count + change.rows.length + (change.changes?.length ?? 0)
        + (change.paragraphFormats?.length ?? 0), 0) ?? 0)
  return ownCount(state) + documentNoteRevisionArchiveOwners(state.noteDeletions ?? [])
    .reduce((count, owner) => count + ownCount(owner.deletion.archive.revisions), 0)
}

export function setDocumentRevisionState(model: DocumentModel, state: DocumentRevisionState): void {
  validateDocumentParagraphRevisionArchives(state)
  const unresolved = state.unresolved.length + documentNoteRevisionArchiveOwners(state.noteDeletions ?? [])
    .reduce((count, owner) => count + owner.deletion.archive.revisions.unresolved.length, 0)
  if (documentPendingRevisionCount(state) + unresolved > changeLimit) throw new RangeError('文档修订数量超出预算。')
  let units = 0
  for (const change of state.tableDeletions ?? []) {
    validateDocumentDeletedTableRevision(change)
    documentDeletedTableLocation(model, change)
    units += JSON.stringify(change).length
    if (units > removedTextLimit) throw new RangeError('归档整表超出修订预算。')
  }
  for (const change of state.paragraphFormats ?? []) {
    validateDocumentParagraphFormatRevision(change)
    units += JSON.stringify(change.before).length
    if (units > removedTextLimit) throw new RangeError('修订保留的原段落属性超出预算。')
  }
  for (const change of state.changes) if (change.kind === DocRevisionKind.Deletion) {
    for (const run of change.runs) units += run.text.length
    if (units > removedTextLimit) throw new RangeError('修订保留的删除文本超出预算。')
  }
  for (const change of state.paragraphs ?? []) if (change.kind === DocRevisionKind.Deletion) {
    for (const run of change.block.runs) units += run.text.length
    for (const child of change.children ?? []) if (child.kind === DocRevisionKind.Deletion) {
      for (const run of child.runs) units += run.text.length
    }
    if (units > removedTextLimit) throw new RangeError('修订保留的删除文本超出预算。')
  }
  for (const change of state.bodyMarkers ?? []) if (change.kind === DocRevisionKind.Deletion) {
    units += JSON.stringify(change.source).length
    if (units > removedTextLimit) throw new RangeError('修订保留的删除正文标记来源超出预算。')
  }
  for (const change of state.tableRows ?? []) if (change.kind === DocRevisionKind.Deletion) {
    units += JSON.stringify(change.row).length + (change.rowStyle ? JSON.stringify(change.rowStyle).length : 0)
      + (change.continuations ? JSON.stringify(change.continuations).length : 0)
      + (change.paragraphFormats ? JSON.stringify(change.paragraphFormats).length : 0)
    for (const child of change.children ?? []) if (child.kind === DocRevisionKind.Deletion) for (const run of child.runs) units += run.text.length
    if (units > removedTextLimit) throw new RangeError('归档表格行超出修订预算。')
  }
  for (const change of state.tableFormats ?? []) {
    units += JSON.stringify(change.before).length
    if (units > removedTextLimit) throw new RangeError('修订保留的原表格属性超出预算。')
  }
  for (const change of state.noteDeletions ?? []) {
    units += JSON.stringify(change.archive).length + JSON.stringify(change.reference).length
    if (units > removedTextLimit) throw new RangeError('修订保留的删除注释及所属资源超出预算。')
  }
  for (const change of state.noteMoves ?? []) {
    units += JSON.stringify(change.reference).length
    if (units > removedTextLimit) throw new RangeError('修订保留的注释移动引用超出预算。')
  }
  if (state.tracking || documentPendingRevisionCount(state) || state.unresolved.length) {
    model.metadata = { ...model.metadata, documentRevisions: state }
  } else if (model.metadata?.documentRevisions !== undefined) {
    delete model.metadata.documentRevisions
  }
}

export interface DocumentRevisionTarget extends TextTarget { host?: DocumentAuxiliaryBlockHost }

/** A paragraph ID has one stored owner. Linked header/footer display replicas
 * must never duplicate a revision or turn it into a body selection. */
export function documentRevisionTargets(model: DocumentModel): Map<string, DocumentRevisionTarget> {
  const targets = new Map<string, DocumentRevisionTarget>(), editingHost = documentEditingBlockHost(model)
  const add = (blocks: DocumentBlock[], host?: DocumentAuxiliaryBlockHost) => {
    for (const point of textTargets({ blocks })) {
      const id = point.cellBlockId ?? point.blockId
      if (targets.has(id)) throw new TypeError('修订段落标识不能由多个内容区共享。')
      targets.set(id, { ...point, ...(host ? { host } : {}) })
    }
  }
  add(model.blocks, editingHost)
  for (const entry of documentStoredBlockHosts(model)) if (!sameDocumentBlockHost(entry.host, editingHost)) add(entry.blocks, entry.host)
  return targets
}

export function documentRevisionTargetBlocks(model: DocumentModel, target: DocumentRevisionTarget): Pick<DocumentModel, 'blocks'> {
  if (!target.host || sameDocumentBlockHost(target.host, documentEditingBlockHost(model))) return model
  return { blocks: documentStoredBlockHosts(model).find(entry => sameDocumentBlockHost(entry.host, target.host))?.blocks ?? [] }
}

export function documentRevisionTargetBlock(model: DocumentModel, target: DocumentRevisionTarget): DocumentBlock | undefined {
  return blockAtPoint(documentRevisionTargetBlocks(model, target), target)
}

export function prepareDocumentRevisionCandidate(model: DocumentModel, actor: DocumentRevisionActor): DocumentRevisionActor {
  if (isDocumentReviewOnly(model)) actor = { ...actor, trackingOverride: true }
  if (actor.trackingOverride !== undefined) candidateTrackingOverrides.set(model, actor.trackingOverride)
  return actor
}

/** Keep concrete edit ranges through same-character replacements and distinguish
 * derived cache refreshes from the author's edits in the same transaction. */
export function noteDocumentRevisionTextEdit(model: DocumentModel, blockId: string, edit: DocumentRevisionTextEditHint, preparedOutsideTransaction = false): void {
  if (!preparedOutsideTransaction && !documentNeedsRevisionBoundaryJournal(model)) return
  let hints = trackedEditHints.get(model)
  if (!hints) { hints = new Map(); trackedEditHints.set(model, hints) }
  const edits = hints.get(blockId) ?? []
  // Later generated label updates can mutate the same run objects. A hint
  // describes the actual source at its own edit boundary, not the final run.
  const hint = { ...edit, ...(edit.beforeRuns ? { beforeRuns: cloneModel(edit.beforeRuns) } : {}),
    ...(edit.afterNoteReferences ? { afterNoteReferences: cloneModel(edit.afterNoteReferences) } : {}),
    ...(edit.afterBodyMarkers ? { afterBodyMarkers: cloneModel(edit.afterBodyMarkers) } : {}) }
  edits.push(hint); hints.set(blockId, edits)
  const boundaries = trackedBoundaryEdits.get(model) ?? []
  boundaries.push({ kind: 'text', blockId, edit: hint }); trackedBoundaryEdits.set(model, boundaries)
}

/** Structural mutations publish their concrete CR ownership beside the text
 * journal, so later edits in the same transaction keep their source order. */
export function noteDocumentRevisionBlockBoundaryEdit(model: DocumentModel, edit: DocumentRevisionBlockBoundaryEdit): void {
  if (!documentNeedsRevisionBoundaryJournal(model)) return
  const boundaries = trackedBoundaryEdits.get(model) ?? []
  boundaries.push({ kind: 'blocks', edit }); trackedBoundaryEdits.set(model, boundaries)
}

export function noteDocumentRevisionTableRowEdit(model: DocumentModel, kind: DocumentTableRowEdit['kind'], tableId: string, rowIds: readonly string[]): void {
  if (!rowIds.length || !documentNeedsRevisionBoundaryJournal(model)) return
  const rows = trackedTableRowEdits.get(model) ?? []
  rows.push({ kind, tableId, rowIds: [...rowIds] })
  trackedTableRowEdits.set(model, rows)
}

export function noteDocumentRevisionTableFormat(model: DocumentModel, tableId: string): void {
  if (!documentNeedsRevisionBoundaryJournal(model)) return
  const tables = trackedTableFormats.get(model) ?? []
  tables.push(tableId)
  trackedTableFormats.set(model, tables)
}

export function documentNeedsRevisionBoundaryJournal(model: DocumentModel): boolean {
  return model.metadata?.documentRevisions !== undefined || candidateTrackingOverrides.get(model) === true
}

export function documentTracksWholeParagraphEdits(model: DocumentModel): boolean {
  return !isDocumentReviewOnly(model) && (candidateTrackingOverrides.get(model) ?? documentRevisionState(model).tracking)
}

/** Atomic note planners publish into an existing candidate object. Their
 * concrete edit journal follows that successful publication, never a failure. */
export function transferDocumentRevisionTextEdits(source: DocumentModel, destination: DocumentModel): void {
  transferDocumentNoteReviewProof(source, destination)
  transferDocumentNoteMovement(source, destination)
  const sourceBoundaries = trackedBoundaryEdits.get(source)
  if (sourceBoundaries && source !== destination) {
    trackedBoundaryEdits.set(destination, [...trackedBoundaryEdits.get(destination) ?? [], ...sourceBoundaries])
    trackedBoundaryEdits.delete(source)
  }
  const sourceRows = trackedTableRowEdits.get(source)
  if (sourceRows && source !== destination) {
    trackedTableRowEdits.set(destination, [...trackedTableRowEdits.get(destination) ?? [], ...sourceRows])
    trackedTableRowEdits.delete(source)
  }
  const sourceFormats = trackedTableFormats.get(source)
  if (sourceFormats && source !== destination) {
    trackedTableFormats.set(destination, [...trackedTableFormats.get(destination) ?? [], ...sourceFormats])
    trackedTableFormats.delete(source)
  }
  const sourceHints = trackedEditHints.get(source)
  if (!sourceHints || source === destination) return
  const target = trackedEditHints.get(destination) ?? new Map<string, DocumentRevisionTextEditHint[]>()
  for (const [blockId, edits] of sourceHints) target.set(blockId, [...(target.get(blockId) ?? []), ...edits])
  trackedEditHints.set(destination, target); trackedEditHints.delete(source)
}

export function inheritDocumentRevisionTracking(source: DocumentModel, destination: DocumentModel): void {
  const override = candidateTrackingOverrides.get(source)
  if (override !== undefined) candidateTrackingOverrides.set(destination, override)
}

/** Accept/reject supplies its own rebase so that a rejected deletion does not
 * become a new tracked insertion and vice versa. */
export function markDocumentRevisionDecision(model: DocumentModel): void { decidedCandidates.add(model) }

function changesReferenceGeometry(hint: DocumentRevisionTextEditHint): boolean {
  return hint.sourceNoteRanks?.start !== hint.sourceNoteRanks?.end
    || hint.beforeRuns !== undefined && hint.afterNoteReferences !== undefined
      && documentNoteReferenceOffsets(hint.beforeRuns).length !== hint.afterNoteReferences.length
}

function verifiedEditHints(before: string, after: string, hints?: readonly DocumentRevisionTextEditHint[]): readonly DocumentRevisionTextEditHint[] | undefined {
  if (!hints?.length || (before.length + after.length) * (hints.length - 1) > 8_000_000) return undefined
  let current = before
  const changed: DocumentRevisionTextEditHint[] = []
  for (const hint of hints) {
    const { start, end, text } = hint
    if (start > end || !isDocumentTextBoundary(current, start) || !isDocumentTextBoundary(current, end)) return undefined
    if (current.slice(start, end) === text && !changesReferenceGeometry(hint)
      && hint.sourceBodyMarkerCounts?.start === hint.sourceBodyMarkerCounts?.end
      && hint.bodyMarkerTotals?.before === hint.bodyMarkerTotals?.after) continue
    current = current.slice(0, start) + text + current.slice(end)
    changed.push(hint)
  }
  return current === after ? changed : undefined
}

function editRanges(before: string, after: string): TextEdit[] {
  const diff = compareOfficeHistoryText(before, after)
  const edits: TextEdit[] = []
  let bi = 0, ai = 0, b = 0, a = 0, oldConsumed = 0, currentConsumed = 0
  while (bi < diff.before.length || ai < diff.after.length) {
    const old = diff.before[bi], current = diff.after[ai]
    if (old?.kind === 'equal' && current?.kind === 'equal') {
      // Either side may have coalesced across an edit on the other side.
      const count = Math.min(old.text.length - oldConsumed, current.text.length - currentConsumed)
      b += count; a += count; oldConsumed += count; currentConsumed += count
      if (oldConsumed === old.text.length) { bi++; oldConsumed = 0 }
      if (currentConsumed === current.text.length) { ai++; currentConsumed = 0 }
      continue
    }
    const beforeStart = b, afterStart = a
    if (old?.kind === 'delete') { b += old.text.length; bi++ }
    if (current?.kind === 'insert') { a += current.text.length; ai++ }
    if (beforeStart === b && afterStart === a) throw new Error('无法对齐修订前后的文本。')
    const previous = edits.at(-1)
    if (previous?.beforeEnd === beforeStart && previous.afterEnd === afterStart) { previous.beforeEnd = b; previous.afterEnd = a }
    else edits.push({ beforeStart, beforeEnd: b, afterStart, afterEnd: a })
  }
  return edits
}

function mapPoint(offset: number, edit: TextEdit, right: boolean): number {
  if (offset < edit.beforeStart) return offset
  if (offset > edit.beforeEnd) return offset + edit.afterEnd - edit.beforeEnd
  if (offset === edit.beforeEnd && edit.beforeStart < edit.beforeEnd) return edit.afterEnd
  return right ? edit.afterEnd : edit.afterStart
}

/** Rebase remaining changes through a concrete edit. Editing the middle of an
 * addition keeps the untouched pieces and does not claim the new text for its author. */
export function rebaseDocumentRevisionsForEdit(changes: readonly DocumentTrackedRevision[], edit: TextEdit, restoredIndex?: number): DocumentTrackedRevision[] {
  const result: DocumentTrackedRevision[] = []
  const compare = (offset: number, rank: number | undefined, end: boolean, bodyRank?: number) => (edit.startNoteReferenceCount === undefined
    ? offset - (end ? edit.beforeEnd : edit.beforeStart)
    : compareDocumentNoteBoundaries(offset, rank ?? 0, end ? edit.beforeEnd : edit.beforeStart,
      (end ? edit.endNoteReferenceCount : edit.startNoteReferenceCount) ?? 0))
      || (edit.startBodyMarkerCount === undefined || bodyRank === undefined ? 0 : bodyRank - ((end ? edit.endBodyMarkerCount : edit.startBodyMarkerCount) ?? 0))
  const point = (offset: number, rank: number | undefined, right: boolean, bodyRank?: number): { offset: number; rank?: number; bodyRank?: number } => {
    if (edit.startNoteReferenceCount === undefined && edit.startBodyMarkerCount === undefined) return { offset: mapPoint(offset, edit, right), rank, bodyRank }
    if (compare(offset, rank, false, bodyRank) < 0) return { offset, rank, bodyRank }
    if (compare(offset, rank, true, bodyRank) > 0) return { offset: offset + edit.afterEnd - edit.beforeEnd,
      rank: rank === undefined ? undefined : rank + (edit.afterEndNoteReferenceCount ?? edit.startNoteReferenceCount ?? 0) - (edit.endNoteReferenceCount ?? edit.startNoteReferenceCount ?? 0),
      bodyRank: bodyRank === undefined ? undefined : bodyRank + (edit.afterEndBodyMarkerCount ?? edit.startBodyMarkerCount ?? 0) - (edit.endBodyMarkerCount ?? edit.startBodyMarkerCount ?? 0) }
    const atEnd = compare(offset, rank, true, bodyRank) === 0
      && (compareDocumentNoteBoundaries(edit.beforeStart, edit.startNoteReferenceCount ?? 0, edit.beforeEnd, edit.endNoteReferenceCount ?? edit.startNoteReferenceCount ?? 0) < 0
        || edit.startBodyMarkerCount !== undefined && edit.startBodyMarkerCount < (edit.endBodyMarkerCount ?? edit.startBodyMarkerCount))
    return { offset: atEnd || right ? edit.afterEnd : edit.afterStart,
      rank: atEnd || right ? edit.afterEndNoteReferenceCount ?? edit.startNoteReferenceCount : edit.startNoteReferenceCount,
      bodyRank: atEnd || right ? edit.afterEndBodyMarkerCount ?? edit.startBodyMarkerCount ?? bodyRank : edit.startBodyMarkerCount ?? bodyRank }
  }
  for (const [index, change] of changes.entries()) {
    if (change.kind === DocRevisionKind.Deletion) {
      if (index === restoredIndex) continue
      const mapped = point(change.startOffset, change.startNoteReferenceCount, restoredIndex !== undefined && index > restoredIndex, change.startBodyMarkerCount)
      result.push({ ...change, startOffset: mapped.offset, endOffset: mapped.offset,
        startNoteReferenceCount: mapped.rank, endNoteReferenceCount: mapped.rank,
        startBodyMarkerCount: mapped.bodyRank, endBodyMarkerCount: mapped.bodyRank }); continue
    }
    const start = change.startOffset, end = change.endOffset
    if (compare(end, change.endNoteReferenceCount, false, change.endBodyMarkerCount) <= 0 || compare(start, change.startNoteReferenceCount, true, change.startBodyMarkerCount) >= 0) {
      const a = point(start, change.startNoteReferenceCount, true, change.startBodyMarkerCount), b = point(end, change.endNoteReferenceCount, false, change.endBodyMarkerCount)
      result.push({ ...change, startOffset: a.offset, endOffset: b.offset, startNoteReferenceCount: a.rank, endNoteReferenceCount: b.rank,
        startBodyMarkerCount: a.bodyRank, endBodyMarkerCount: b.bodyRank }); continue
    }
    const left = compare(start, change.startNoteReferenceCount, false, change.startBodyMarkerCount) < 0
    if (left) result.push({ ...change, endOffset: edit.afterStart, endNoteReferenceCount: edit.startNoteReferenceCount ?? change.endNoteReferenceCount,
      endBodyMarkerCount: edit.startBodyMarkerCount ?? change.endBodyMarkerCount })
    if (compare(end, change.endNoteReferenceCount, true, change.endBodyMarkerCount) > 0) {
      const mapped = point(end, change.endNoteReferenceCount, false, change.endBodyMarkerCount)
      result.push({ ...change, id: left ? documentId('revision') : change.id, startOffset: edit.afterEnd, endOffset: mapped.offset,
        startNoteReferenceCount: edit.afterEndNoteReferenceCount ?? edit.startNoteReferenceCount ?? change.startNoteReferenceCount, endNoteReferenceCount: mapped.rank,
        startBodyMarkerCount: edit.afterEndBodyMarkerCount ?? edit.startBodyMarkerCount ?? change.startBodyMarkerCount,
        endBodyMarkerCount: mapped.bodyRank })
    }
  }
  return result
}

function distributeFieldResultRevisions(changes: readonly DocumentTrackedRevision[],
  paragraphs: NonNullable<DocumentRevisionFieldCacheEdit['resultParagraphs']>): DocumentTrackedRevision[] {
  return changes.flatMap(change => {
    const result: DocumentTrackedRevision[] = []
    for (const { blockId, offset, length } of paragraphs) {
      if (offset > change.endOffset) break
      if (offset + length < change.startOffset) continue
      if (change.kind === DocRevisionKind.Deletion) {
        const point = change.startOffset - offset
        return [{ ...change, blockId, startOffset: point, endOffset: point }]
      }
      const startOffset = Math.max(0, change.startOffset - offset), endOffset = Math.min(length, change.endOffset - offset)
      if (startOffset < endOffset) result.push({ ...change, id: result.length ? documentId('revision') : change.id, blockId, startOffset, endOffset })
    }
    return result
  })
}

/** Apply generated field text without attributing it to the current editor. A
 * multi-paragraph result moves surviving tail revisions into its first block. */
export function rebaseDocumentRevisionsForFieldCaches(model: DocumentModel, edits: readonly DocumentRevisionFieldCacheEdit[],
  cacheBlocks?: DocumentModel['blocks']): void {
  trackedEditHints.delete(model)
  if (!edits.length) return
  const state = documentRevisionState(model)
  if (!state.tracking && !state.changes.length && candidateTrackingOverrides.get(model) !== true) return
  if (state.changes.length) {
    const byBlock = new Map<string, DocumentTrackedRevision[]>()
    for (const change of state.changes) {
      const block = byBlock.get(change.blockId) ?? []
      block.push(change); byBlock.set(change.blockId, block)
    }
    for (const { paragraphs, resultParagraphs, start, end, resultLength } of edits) {
      const first = paragraphs[0]!
      const affected = paragraphs.flatMap(({ blockId, offset }) => {
        const changes = byBlock.get(blockId) ?? []
        if (blockId !== first.blockId) byBlock.delete(blockId)
        return changes.map(change => ({ ...change, blockId: first.blockId,
          startOffset: offset + change.startOffset, endOffset: offset + change.endOffset }))
      })
      if (!affected.length) continue
      const edit = { beforeStart: start, beforeEnd: end, afterStart: start, afterEnd: start + resultLength }
      const mapped = affected.flatMap(change => {
        // An existing insertion that owns the whole result keeps that result
        // after refresh, with its original author and revision ID.
        if (change.kind === DocRevisionKind.Insertion && change.startOffset <= start && change.endOffset >= end
          && (start < end || change.startOffset < start && change.endOffset > end)) {
          const endOffset = change.endOffset + resultLength - (end - start)
          return endOffset > change.startOffset ? [{ ...change, endOffset }] : []
        }
        return rebaseDocumentRevisionsForEdit([change], edit)
      })
      if (resultParagraphs) {
        byBlock.delete(first.blockId)
        for (const change of distributeFieldResultRevisions(mapped, resultParagraphs)) {
          const block = byBlock.get(change.blockId) ?? []
          block.push(change); byBlock.set(change.blockId, block)
        }
      } else byBlock.set(first.blockId, sortDocumentRevisions(mapped))
    }
    const changes = [...documentRevisionTargets(model).keys()].flatMap(blockId => sortDocumentRevisions(byBlock.get(blockId) ?? []))
    if (changes.length !== [...byBlock.values()].reduce((count, block) => count + block.length, 0)) throw new RangeError('字段更新后无法定位全部修订。')
    setDocumentRevisionState(model, { ...state, changes })
  }
  // The plan retains a separate copy of the refreshed blocks. A later hook in
  // the explicit command can still record edits against this cache baseline.
  if (cacheBlocks) fieldCacheBases.set(model, { ...model, blocks: cacheBlocks, metadata: { ...model.metadata } })
}

function outsidePendingInsertions(start: number, end: number, changes: readonly DocumentTrackedRevision[]): Array<[number, number]> {
  const ranges: Array<[number, number]> = []
  let position = start
  for (const change of changes) if (change.kind === DocRevisionKind.Insertion && change.endOffset > position && change.startOffset < end) {
    if (change.startOffset > position) ranges.push([position, change.startOffset])
    position = Math.min(end, change.endOffset)
  }
  if (position < end) ranges.push([position, end])
  return ranges
}

/** Inline author attribution is shared by ordinary edits and structural-journal
 * replay. A CR move must not silently accept text typed earlier or later in
 * the same transaction, or assign that text to an older insertion's author. */
function appendDocumentRevisionTextEdit(revisions: DocumentTrackedRevision[], previous: readonly DocumentTrackedRevision[], edit: TextEdit,
  originals: readonly DocumentRun[], options: { blockId: string; actor: DocumentRevisionActor; date: string;
    preservesInlineBreaks: boolean; trackableInsertion: boolean | undefined }): DocumentTrackedRevision[] {
  const { blockId, actor, date, preservesInlineBreaks, trackableInsertion } = options
  const startRank = edit.startNoteReferenceCount, endRank = edit.endNoteReferenceCount
  const common = { blockId, author: actor.author || actor.userId, authorId: actor.userId, date,
    startNoteReferenceCount: startRank, endNoteReferenceCount: startRank,
    ...(edit.startBodyMarkerCount === undefined ? {} : { startBodyMarkerCount: edit.startBodyMarkerCount, endBodyMarkerCount: edit.startBodyMarkerCount }) }
  const removals: Array<{ from: number; revision: DocumentTrackedRevision }> = []
  for (const [start, end] of outsidePendingInsertions(edit.beforeStart, edit.beforeEnd, previous)) {
    const runs = partitionDocumentContentControlNoteRuns(originals, { startOffset: start, endOffset: end,
      startNoteReferenceCount: start === edit.beforeStart ? startRank : undefined,
      endNoteReferenceCount: end === edit.beforeEnd ? endRank : undefined }).selected
    if (!canTrackDocumentInlineRuns(runs, preservesInlineBreaks)) continue
    removals.push({ from: start, revision: { ...common, id: documentId('revision'), kind: 'deletion',
      startOffset: edit.afterStart, endOffset: edit.afterStart, runs: cloneModel(runs) } })
  }
  // Earlier source offsets remain earlier when deletions share a current caret.
  for (const removal of removals.reverse()) {
    const after = previous.findIndex(change => change.kind === DocRevisionKind.Deletion && change.startOffset > removal.from)
    const next = after < 0 ? -1 : revisions.findIndex(change => change.id === previous[after]!.id)
    revisions.splice(next < 0 ? revisions.length : next, 0, removal.revision)
  }
  if (edit.afterStart < edit.afterEnd && trackableInsertion) {
    revisions.push({ ...common, id: documentId('revision'), kind: 'insertion', startOffset: edit.afterStart, endOffset: edit.afterEnd,
      endNoteReferenceCount: edit.afterEndNoteReferenceCount })
  }
  return sortDocumentRevisions(revisions)
}

export function sortDocumentRevisions(changes: DocumentTrackedRevision[]): DocumentTrackedRevision[] {
  return changes.sort((a, b) => a.startOffset - b.startOffset
    || (a.startNoteReferenceCount ?? 0) - (b.startNoteReferenceCount ?? 0)
    || (a.startBodyMarkerCount ?? 0) - (b.startBodyMarkerCount ?? 0)
    || Number(a.kind === DocRevisionKind.Insertion) - Number(b.kind === DocRevisionKind.Insertion))
}

/** Body decorations are independent atoms. A tracked text addition can span
 * their positions, but each native insertion wrapper must stop before the
 * marker and resume after it without claiming ownership of the marker. */
export function splitDocumentRevisionsAtBodyMarkers(block: DocumentBlock, changes: readonly DocumentTrackedRevision[]): DocumentTrackedRevision[] {
  const markers = documentNoteBodyMarkerCollection(block)?.markers
  if (!markers?.length) return [...changes]
  const references = documentNoteReferenceOffsets(block.runs)
  return changes.flatMap(change => {
    const startRank = assertDocumentNoteReferenceBoundaryRank(references, change.startOffset, change.startNoteReferenceCount)
    const endRank = assertDocumentNoteReferenceBoundaryRank(references, change.endOffset, change.endNoteReferenceCount)
    const first = documentNoteBodyMarkerBoundaryCount(markers, change.startOffset, startRank, change.startBodyMarkerCount, true)
    const last = documentNoteBodyMarkerBoundaryCount(markers, change.endOffset, endRank, change.endBodyMarkerCount, change.kind === DocRevisionKind.Deletion)
    if (first > last || change.kind === DocRevisionKind.Deletion && first !== last) throw new RangeError('文字修订的独立正文标记边界无效。')
    if (change.kind === DocRevisionKind.Deletion || first === last) return [{ ...change, startBodyMarkerCount: first, endBodyMarkerCount: last }]
    if (startRank !== endRank) throw new RangeError('文字插入修订不能同时跨越注释实体。')
    const pieces: DocumentTrackedRevision[] = []
    let start = change.startOffset, bodyRank = first
    const append = (end: number) => {
      if (start < end) pieces.push({ ...change, id: pieces.length ? documentId('revision') : change.id,
        startOffset: start, endOffset: end, startNoteReferenceCount: startRank, endNoteReferenceCount: endRank,
        startBodyMarkerCount: bodyRank, endBodyMarkerCount: bodyRank })
    }
    for (let index = first; index < last; index++) {
      const marker = markers[index]!
      if (marker.noteReferenceCount !== startRank || marker.offset < start || marker.offset > change.endOffset) {
        throw new RangeError('文字插入修订的正文标记来源顺序无效。')
      }
      append(marker.offset); start = marker.offset; bodyRank = index + 1
    }
    append(change.endOffset)
    return pieces
  })
}

/** A Word line break arrives as LF in an inline run; the editor uses U+2028
 * so its range mutation does not create a new paragraph. Both use one UTF-16 unit. */
export function documentRevisionInlineText(text: string): string { return text.replaceAll('\n', '\u2028') }

/** Preserve paragraph topology, relationships and canonical text as the source
 * of truth. Revision metadata carries only pending plain/rich inline text. */
export function canTrackDocumentInlineRuns(runs: readonly DocumentRun[], allowSoftBreaks = false): boolean {
  return runs.every(run => !/[\uFFFC\r\u2029]/u.test(run.text) && (allowSoftBreaks || !run.text.includes('\n'))
    && !run.metadata?.note && !run.metadata?.noteReference && !run.metadata?.footnoteId && !run.metadata?.endnoteId
    && !run.metadata?.noteBodyMarker && !run.metadata?.shapeAtom && !run.metadata?.chartAtom && !run.metadata?.imageAtom
    && !run.metadata?.latexFormula)
}

function assertDocumentTrackedRevisionBoundaries(block: DocumentBlock, revisions: readonly DocumentTrackedRevision[]): void {
  const text = runText(block.runs), references = documentNoteReferenceOffsets(block.runs), markers = documentNoteBodyMarkerCollection(block)
  for (const revision of revisions) {
    if (revision.endOffset < revision.startOffset || !isDocumentTextBoundary(text, revision.startOffset)
      || !isDocumentTextBoundary(text, revision.endOffset)) throw new RangeError('修订端点不在 UTF-16 文本边界。')
    const start = assertDocumentNoteReferenceBoundaryRank(references, revision.startOffset, revision.startNoteReferenceCount)
    const end = assertDocumentNoteReferenceBoundaryRank(references, revision.endOffset, revision.endNoteReferenceCount)
    if (start !== end) throw new RangeError('文字修订不能包含未建模的注释实体增删。')
    if (revision.startBodyMarkerCount !== undefined || revision.endBodyMarkerCount !== undefined) {
      const first = documentNoteBodyMarkerBoundaryCount(markers?.markers ?? [], revision.startOffset, start, revision.startBodyMarkerCount, true)
      const last = documentNoteBodyMarkerBoundaryCount(markers?.markers ?? [], revision.endOffset, end, revision.endBodyMarkerCount, revision.kind === DocRevisionKind.Deletion)
      if (first !== last) throw new RangeError('文字修订不能包含未建模的独立正文标记。')
    }
  }
}

/** The transaction invokes this on its final candidate before history is
 * published. Undo/redo uses already reconciled snapshots and does not retrack. */
export function reconcileDocumentRevisionsAfterEdit(before: DocumentModel, after: DocumentModel, actor: DocumentRevisionActor): void {
  assertDocumentReviewProtectionCandidateSettings(before, after)
  const protectionBase = before
  const reviewOnly = isDocumentReviewOnly(protectionBase)
  const noteReviewProof = consumeDocumentNoteReviewProof(before, after)
  const noteCancellation = consumeDocumentNoteInsertionCancellation(before, after)
  const noteMovement = takeDocumentNoteMovement(after)
  const cacheBase = fieldCacheBases.get(after)
  if (reviewOnly && cacheBase) throw new Error(DOCUMENT_REVIEW_ONLY_ERROR)
  if (cacheBase) { before = cacheBase; fieldCacheBases.delete(after) }
  const hints = trackedEditHints.get(after)
  trackedEditHints.delete(after)
  const recordedBoundaries = trackedBoundaryEdits.get(after) ?? []
  trackedBoundaryEdits.delete(after)
  const tableRowEdits = trackedTableRowEdits.get(after) ?? []
  trackedTableRowEdits.delete(after)
  const tableFormatEdits = trackedTableFormats.get(after) ?? []
  trackedTableFormats.delete(after)
  candidateTrackingOverrides.delete(after)
  // Form fills have sealed their content and have already checked existing
  // revision anchors. Authoring preferences cannot add a new tracked edit.
  if (restrictedDocumentMutationKind(after) === 'form') return
  if (noteCancellation) {
    if (noteCancellation.userId !== undefined && noteCancellation.userId !== actor.userId
      || reviewOnly && noteCancellation.authors.some(author => author !== actor.userId)) throw new Error(DOCUMENT_REVIEW_ONLY_ERROR)
    noteDocumentReviewProtectionReconciled(protectionBase, after)
    return
  }
  if (reviewOnly && decidedCandidates.has(after)) throw new Error(DOCUMENT_REVIEW_ONLY_ERROR)
  if (decidedCandidates.has(after) || !reviewOnly && before.metadata?.documentRevisions === undefined
    && after.metadata?.documentRevisions === undefined && actor.trackingOverride !== true) return
  let oldState = documentRevisionState(before)
  const state = documentRevisionState(after)
  if (reviewOnly && !equivalentModelData(oldState, state)) throw new Error(DOCUMENT_REVIEW_ONLY_ERROR)
  if (!equivalentModelData(oldState.paragraphs ?? [], state.paragraphs ?? [])) throw new Error('整段修订必须通过正式审阅事务修改。')
  if (!equivalentModelData(oldState.paragraphFormats ?? [], state.paragraphFormats ?? [])) throw new Error('段落格式修订必须通过正式审阅事务修改。')
  if (!equivalentModelData(oldState.tableRows ?? [], state.tableRows ?? [])) throw new Error('表格行修订必须通过正式审阅事务修改。')
  if (!equivalentModelData(oldState.tableDeletions ?? [], state.tableDeletions ?? [])) throw new Error('整表修订必须通过正式审阅事务修改。')
  if (!equivalentModelData(oldState.tableFormats ?? [], state.tableFormats ?? [])) throw new Error('表格属性修订必须通过正式审阅事务修改。')
  if (!equivalentModelData(oldState.notes ?? [], state.notes ?? [])) throw new Error('注释实体修订必须通过正式审阅事务修改。')
  if (!equivalentModelData(oldState.noteDeletions ?? [], state.noteDeletions ?? [])) throw new Error('注释删除修订必须通过正式审阅事务修改。')
  if (!equivalentModelData(oldState.noteMoves ?? [], state.noteMoves ?? [])) throw new Error('注释移动修订必须通过正式审阅事务修改。')
  if (!equivalentModelData(oldState.bodyMarkers ?? [], state.bodyMarkers ?? [])) throw new Error('正文标记修订必须通过正式审阅事务修改。')
  const tracking = reviewOnly || (actor.trackingOverride ?? oldState.tracking)
  if (!tracking && !oldState.changes.length && !oldState.notes?.length && !oldState.noteDeletions?.length && !oldState.noteMoves?.length
    && !oldState.paragraphs?.length && !oldState.paragraphFormats?.length && !oldState.tableRows?.length && !oldState.tableDeletions?.length
    && !oldState.tableFormats?.length && !oldState.bodyMarkers?.length) return
  const deletedNotes = captureDocumentNoteDeletions(before, after, oldState, tracking, actor)
  const notes = reconcileDocumentNoteInsertions(before, after, oldState.notes ?? [], tracking, actor)
  const movedInsertion = noteMovement && oldState.notes?.find(change => change.noteKind === noteMovement.noteKind && change.noteId === noteMovement.noteId)
  if (reviewOnly && movedInsertion && (movedInsertion.authorId ?? movedInsertion.author) !== actor.userId) throw new Error(DOCUMENT_REVIEW_ONLY_ERROR)
  const cancelledBlocks = new Set<string>()
  const archivedMoves = new Set(deletedNotes.flatMap(change => (change.archive.revisions.noteMoves ?? []).map(move => move.id)))
  for (const change of deletedNotes) for (const id of change.archive.blockIds) cancelledBlocks.add(id)
  const survivingInsertions = new Set(notes.map(change => JSON.stringify([change.noteKind, change.noteId])))
  for (const change of oldState.notes ?? []) if (!survivingInsertions.has(JSON.stringify([change.noteKind, change.noteId]))) {
    if (reviewOnly && (change.authorId ?? change.author) !== actor.userId) throw new Error(DOCUMENT_REVIEW_ONLY_ERROR)
    for (const id of documentNoteRevisionDescendants(before, change).blocks) cancelledBlocks.add(id)
  }
  if (cancelledBlocks.size) oldState = { ...oldState,
    changes: oldState.changes.filter(change => !cancelledBlocks.has(change.blockId)),
    paragraphFormats: oldState.paragraphFormats?.filter(change => !cancelledBlocks.has(change.blockId)),
    paragraphs: oldState.paragraphs?.filter(change => !cancelledBlocks.has(change.kind === DocRevisionKind.Insertion ? change.blockId : change.beforeBlockId)),
    bodyMarkers: oldState.bodyMarkers?.filter(change => !cancelledBlocks.has(change.kind === DocRevisionKind.Insertion ? change.blockId : change.anchor.blockId)),
    noteDeletions: oldState.noteDeletions?.filter(change => !cancelledBlocks.has(change.anchor.blockId)),
    noteMoves: oldState.noteMoves?.filter(change => !archivedMoves.has(change.id) && !cancelledBlocks.has(change.blockId)),
    unresolved: oldState.unresolved.filter(change => !change.blockIds.length || !change.blockIds.every(id => cancelledBlocks.has(id))) }
  const date = actor.date ?? new Date().toISOString()
  const tableFormats = reconcileTrackedDocumentTableFormats(before, after, oldState.tableFormats ?? [], tableFormatEdits, tracking && !reviewOnly, actor, date)
  const tableRows = tracking && !reviewOnly ? reconcileTrackedDocumentTableRows(before, after, oldState, tableRowEdits, actor, date) : oldState.tableRows ?? []
  const tableDeletions = captureTrackedDocumentDeletedTables(before, after, oldState,
    tracking && !reviewOnly ? tableRowEdits : [], actor, date)
  assertArchivedRowPictureOwners(after, tableRows, tableDeletions)
  for (const change of tableRows) {
    const owner = documentTableRowRevisionOwner(after, change)
    if (!owner) throw new Error('请先处理表格行修订，再移除对应行。')
    if (change.kind === DocRevisionKind.Deletion) validateDocumentArchivedTableRow(owner.table, owner.row, change)
    else if (!supportsDocumentTableRowInsertionRevision(owner.block, owner.row)) throw new Error('请先处理插入行修订，再改变这行的内容结构。')
  }
  const removals = tracking && !reviewOnly
    ? captureTrackedDocumentParagraphRemovals(before, after, oldState, recordedBoundaries, actor, date) : undefined
  const paragraphs = removals?.paragraphs ?? oldState.paragraphs ?? []
  const boundaryEdits = removals?.boundaryEdits ?? recordedBoundaries
  const archivedRowChanges = new Set(tableRows.flatMap(change => change.kind === DocRevisionKind.Deletion ? change.children?.map(child => child.id) ?? [] : []))
  for (const change of tableDeletions) for (const child of change.changes ?? []) archivedRowChanges.add(child.id)
  const liveChanges = removals?.archived.size || archivedRowChanges.size
    ? oldState.changes.filter(change => !removals?.archived.has(change.blockId) && !archivedRowChanges.has(change.id)) : oldState.changes
  assertPendingParagraphRevisionsSurviveEdit(before, after, paragraphs, tracking ? (source, destination, parent) => {
    const edits = editRanges(runText(source.runs), runText(destination.runs))
    if (reviewOnly && (parent.authorId ?? parent.author) !== actor.userId && edits.some(edit => edit.beforeStart < edit.beforeEnd)) {
      throw new Error(DOCUMENT_REVIEW_ONLY_ERROR)
    }
    // The native whole-paragraph owner remains intact. Changed text becomes
    // independent child revisions in the normal reconciler below, while
    // unchanged characters, formatting and source properties stay untouched.
    assertProtectedDocumentRunSurface(source.runs, destination.runs, edits)
  } : undefined, removals?.archived)
  const oldTargets = documentRevisionTargets(before), newTargets = documentRevisionTargets(after)
  const structuralBlocks = new Set(boundaryEdits.flatMap(entry => entry.kind === 'blocks'
    ? [...entry.edit.before, ...entry.edit.after].map(paragraph => paragraph.id) : []))
  const journalSources = new Map<string, { block: DocumentBlock; host?: DocumentAuxiliaryBlockHost }>()
  const journalDestinations = new Map<string, { block: DocumentBlock; host?: DocumentAuxiliaryBlockHost }>()
  for (const id of structuralBlocks) {
    const original = oldTargets.get(id), current = newTargets.get(id)
    const source = original && documentRevisionTargetBlock(before, original), destination = current && documentRevisionTargetBlock(after, current)
    if (source) journalSources.set(id, { block: source, host: original?.host })
    if (destination) journalDestinations.set(id, { block: destination, host: current?.host })
  }
  const journal = replayDocumentRevisionBoundaryJournal(journalSources, journalDestinations, liveChanges, boundaryEdits,
    tracking && !reviewOnly ? (blockId, pending, edit, hint) => appendDocumentRevisionTextEdit(
      rebaseDocumentRevisionsForEdit(sortDocumentRevisions(pending), edit), pending, edit, hint.beforeRuns!, {
        blockId, actor, date, trackableInsertion: hint.trackableInsertion,
        preservesInlineBreaks: !journalSources.get(blockId)?.block.metadata.nativeComplexInlineBreak
          && !journalDestinations.get(blockId)?.block.metadata.nativeComplexInlineBreak,
      }) : undefined)
  const byBlock = new Map<string, DocumentTrackedRevision[]>()
  for (const change of [...liveChanges.filter(change => !journal.blocks.has(change.blockId)), ...journal.changes]) {
    const entries = byBlock.get(change.blockId) ?? []
    entries.push(change); byBlock.set(change.blockId, entries)
    if (!newTargets.has(change.blockId)) throw new Error('此结构编辑会移除尚待处理的修订。请先处理该修订。')
  }
  // Do not represent changes to paragraph boundaries as text deletion and
  // reinsertion. The shared document structure still applies normally.
  const sameTopology = oldTargets.size - (removals?.archived.size ?? 0) === newTargets.size && [...oldTargets].every(([id, target]) => {
    if (removals?.archived.has(id)) return true
    const current = newTargets.get(id)
    return current && sameDocumentBlockHost(target.host, current.host)
  })
  if (reviewOnly && !sameTopology && !noteReviewProof) throw new Error(DOCUMENT_REVIEW_ONLY_ERROR)
  const runPairs = new Map<DocumentBlock, DocumentBlock>(), htmlInvalidated = new Set<DocumentBlock>()
  const noteTopologyOnly = [...oldTargets].every(([id, target]) => newTargets.has(id) || target.host?.kind === DocHostKind.Note)
    && [...newTargets].every(([id, target]) => oldTargets.has(id) || target.host?.kind === DocHostKind.Note)
  const capture = tracking && (sameTopology || noteTopologyOnly)
  const changes: DocumentTrackedRevision[] = []
  const markerEdits = new Map<string, TextEdit[]>(), markerBlocks = new Set((oldState.bodyMarkers ?? []).map(change => change.kind === DocRevisionKind.Insertion ? change.blockId : change.anchor.blockId))
  for (const change of [...oldState.noteDeletions ?? [], ...deletedNotes]) markerBlocks.add(change.anchor.blockId)
  for (const move of oldState.noteMoves ?? []) markerBlocks.add(move.from.blockId)
  for (const owner of documentNoteRevisionArchiveOwners([...oldState.noteDeletions ?? [], ...deletedNotes])) {
    for (const move of owner.deletion.archive.revisions.noteMoves ?? []) markerBlocks.add(move.from.blockId)
  }
  if (noteMovement) markerBlocks.add(noteMovement.from.blockId)
  for (const [blockId, target] of newTargets) {
    if (journal.blocks.has(blockId)) {
      const block = documentRevisionTargetBlock(after, target)
      if (!block) throw new RangeError('结构修订映射后的实际段落不存在。')
      const revisions = sortDocumentRevisions(splitDocumentRevisionsAtBodyMarkers(block, byBlock.get(blockId) ?? []))
      assertDocumentTrackedRevisionBoundaries(block, revisions)
      changes.push(...revisions)
      continue
    }
    const oldTarget = oldTargets.get(blockId)
    if (!oldTarget || !capture && !byBlock.has(blockId) && !markerBlocks.has(blockId)) continue
    const previous = documentRevisionTargetBlock(before, oldTarget), candidate = documentRevisionTargetBlock(after, target)
    if (!previous || !candidate) continue
    const oldText = runText(previous.runs), text = runText(candidate.runs)
    let revisions = sortDocumentRevisions(splitDocumentRevisionsAtBodyMarkers(previous, byBlock.get(blockId) ?? []))
    let workingReferences = documentNoteReferenceOffsets(previous.runs)
    revisions = revisions.map(change => ({ ...change,
      startNoteReferenceCount: assertDocumentNoteReferenceBoundaryRank(workingReferences, change.startOffset, change.startNoteReferenceCount),
      endNoteReferenceCount: assertDocumentNoteReferenceBoundaryRank(workingReferences, change.endOffset, change.endNoteReferenceCount) }))
    const blockHints = hints?.get(blockId)
    if (oldText !== text || blockHints?.some(hint => changesReferenceGeometry(hint)
      || hint.sourceBodyMarkerCounts?.start !== hint.sourceBodyMarkerCounts?.end || hint.bodyMarkerTotals?.before !== hint.bodyMarkerTotals?.after)) {
      const preservesInlineBreaks = !previous.metadata.nativeComplexInlineBreak && !candidate.metadata.nativeComplexInlineBreak
      if (reviewOnly && !preservesInlineBreaks && !noteReviewProof) throw new Error(DOCUMENT_REVIEW_ONLY_ERROR)
      const verified = verifiedEditHints(oldText, text, blockHints)
      const edits = verified ? verified.map(({ start, end, text }): TextEdit => ({ beforeStart: start, beforeEnd: end,
        afterStart: start, afterEnd: start + text.length })) : editRanges(oldText, text).reverse()
      // Unknown writes mixed with a derived refresh cannot be attributed safely.
      const containsUnverifiedCache = !verified && blockHints?.some(hint => !hint.beforeRuns)
      if (reviewOnly && !noteReviewProof) {
        if (blockHints?.some(hint => !hint.beforeRuns) || oldState.unresolved.some(revision => revision.blockIds.includes(blockId))) {
          throw new Error(DOCUMENT_REVIEW_ONLY_ERROR)
        }
        const ranges = verified?.length === 1 ? edits : verified ? editRanges(oldText, text) : [...edits].reverse()
        assertProtectedDocumentRunSurface(previous.runs, candidate.runs, ranges)
        runPairs.set(previous, candidate); htmlInvalidated.add(candidate)
        const owner = target.row !== undefined && findDocumentBlock(documentRevisionTargetBlocks(after, target), target.blockId)
        if (owner) htmlInvalidated.add(owner)
      }
      if (!sameTopology && !verified && revisions.length && edits.some(edit => revisions.some(revision =>
        revision.startOffset <= edit.beforeEnd && revision.endOffset >= edit.beforeStart))) {
        throw new Error('此结构编辑会改变尚待处理的修订。请先处理该修订。')
      }
      for (const [index, sourceEdit] of edits.entries()) {
        const hint = verified?.[index]
        const references = hint?.beforeRuns ? documentNoteReferenceOffsets(hint.beforeRuns) : workingReferences
        const startRank = assertDocumentNoteReferenceBoundaryRank(references, sourceEdit.beforeStart, hint?.sourceNoteRanks?.start)
        const endRank = assertDocumentNoteReferenceBoundaryRank(references, sourceEdit.beforeEnd, hint?.sourceNoteRanks?.end)
        const edit: TextEdit = { ...sourceEdit, afterStart: sourceEdit.beforeStart,
          startNoteReferenceCount: startRank, endNoteReferenceCount: endRank,
          startBodyMarkerCount: hint?.sourceBodyMarkerCounts?.start, endBodyMarkerCount: hint?.sourceBodyMarkerCounts?.end,
          afterEnd: sourceEdit.beforeStart + sourceEdit.afterEnd - sourceEdit.afterStart }
        workingReferences = hint?.afterNoteReferences ? [...hint.afterNoteReferences]
          : documentNoteReferenceOffsetsAfterTextEdit(references, edit.beforeStart, edit.beforeEnd, edit.afterEnd - edit.afterStart, { start: startRank, end: endRank })
        edit.afterEndNoteReferenceCount = workingReferences.length - (references.length - endRank)
        if (hint?.bodyMarkerTotals && edit.endBodyMarkerCount !== undefined) {
          edit.afterEndBodyMarkerCount = hint.bodyMarkerTotals.after - (hint.bodyMarkerTotals.before - edit.endBodyMarkerCount)
        }
        const blockEdits = markerEdits.get(blockId) ?? []
        blockEdits.push(edit); markerEdits.set(blockId, blockEdits)
        const originals = hint?.beforeRuns ?? previous.runs
        const oldRevisions = revisions
        if (reviewOnly && !noteReviewProof) {
          const removed = partitionDocumentContentControlNoteRuns(originals, { startOffset: edit.beforeStart, endOffset: edit.beforeEnd,
            startNoteReferenceCount: startRank, endNoteReferenceCount: endRank }).selected
          if (!canTrackDocumentInlineRuns(removed, preservesInlineBreaks) || edit.beforeStart < edit.beforeEnd && oldRevisions.some(change => change.kind === DocRevisionKind.Insertion
            && change.startOffset < edit.beforeEnd && change.endOffset > edit.beforeStart
            && (change.authorId ?? change.author) !== actor.userId)) throw new Error(DOCUMENT_REVIEW_ONLY_ERROR)
        }
        revisions = rebaseDocumentRevisionsForEdit(revisions, edit)
        if (!capture || containsUnverifiedCache || hint && !hint.beforeRuns) continue
        const trackableInsertion = hint ? hint.trackableInsertion
          : canTrackDocumentInlineRuns(sliceRuns(candidate.runs, sourceEdit.afterStart, sourceEdit.afterEnd), preservesInlineBreaks)
        if (reviewOnly && !noteReviewProof && edit.afterStart < edit.afterEnd && !trackableInsertion) throw new Error(DOCUMENT_REVIEW_ONLY_ERROR)
        revisions = appendDocumentRevisionTextEdit(revisions, oldRevisions, edit, originals,
          { blockId, actor, date, preservesInlineBreaks, trackableInsertion })
      }
    }
    revisions = splitDocumentRevisionsAtBodyMarkers(candidate, revisions)
    assertDocumentTrackedRevisionBoundaries(candidate, revisions)
    changes.push(...revisions)
  }
  const ownedMarkerBlocks = new Set(cancelledBlocks)
  for (const change of notes) if (!(oldState.notes ?? []).some(previous => previous.id === change.id)) {
    for (const id of documentNoteRevisionDescendants(after, change).blocks) ownedMarkerBlocks.add(id)
  }
  const mapAnchor = (point: import('./document-body-marker-revisions').DocumentBodyMarkerAnchor) => {
    let mapped = { ...point }, structural = false
    for (const entry of boundaryEdits) {
      if (entry.kind === 'blocks') {
        const next = mapDocumentRevisionBlockBoundary(mapped, entry.edit)
        if (next) { mapped = next; structural = true }
        continue
      }
      if (entry.blockId !== mapped.blockId) continue
      const hint = entry.edit, references = hint.beforeRuns ? documentNoteReferenceOffsets(hint.beforeRuns) : undefined
      const startRank = references ? assertDocumentNoteReferenceBoundaryRank(references, hint.start, hint.sourceNoteRanks?.start)
        : hint.sourceNoteRanks?.start
      const endRank = references ? assertDocumentNoteReferenceBoundaryRank(references, hint.end, hint.sourceNoteRanks?.end)
        : hint.sourceNoteRanks?.end
      const sourceCount = references?.length ?? hint.afterNoteReferences?.length
      const edit: TextEdit = { beforeStart: hint.start, beforeEnd: hint.end, afterStart: hint.start, afterEnd: hint.start + hint.text.length,
        startNoteReferenceCount: startRank, endNoteReferenceCount: endRank,
        ...(hint.afterNoteReferences && sourceCount !== undefined && endRank !== undefined
          ? { afterEndNoteReferenceCount: hint.afterNoteReferences.length - (sourceCount - endRank) } : {}),
        startBodyMarkerCount: hint.sourceBodyMarkerCounts?.start, endBodyMarkerCount: hint.sourceBodyMarkerCounts?.end,
        ...(hint.bodyMarkerTotals && hint.sourceBodyMarkerCounts
          ? { afterEndBodyMarkerCount: hint.bodyMarkerTotals.after - (hint.bodyMarkerTotals.before - hint.sourceBodyMarkerCounts.end) } : {}),
      }
      const anchor: DocumentTrackedRevision = { id: '', kind: 'deletion', author: '', runs: [], blockId: mapped.blockId,
        startOffset: mapped.offset, endOffset: mapped.offset, startNoteReferenceCount: mapped.noteReferenceCount, endNoteReferenceCount: mapped.noteReferenceCount,
        startBodyMarkerCount: mapped.bodyMarkerCount, endBodyMarkerCount: mapped.bodyMarkerCount }
      const next = rebaseDocumentRevisionsForEdit([anchor], edit)[0]!
      mapped = { blockId: mapped.blockId, offset: next.startOffset, noteReferenceCount: next.startNoteReferenceCount ?? 0,
        bodyMarkerCount: next.startBodyMarkerCount ?? 0 }
    }
    if (structural) return { anchor: mapped, structural }
    let anchor: DocumentTrackedRevision = { id: '', kind: 'deletion', author: '', runs: [], blockId: point.blockId,
      startOffset: point.offset, endOffset: point.offset, startNoteReferenceCount: point.noteReferenceCount, endNoteReferenceCount: point.noteReferenceCount,
      startBodyMarkerCount: point.bodyMarkerCount, endBodyMarkerCount: point.bodyMarkerCount }
    for (const edit of markerEdits.get(point.blockId) ?? []) anchor = rebaseDocumentRevisionsForEdit([anchor], edit)[0]!
    return { anchor: { blockId: point.blockId, offset: anchor.startOffset, noteReferenceCount: anchor.startNoteReferenceCount ?? 0,
      bodyMarkerCount: anchor.startBodyMarkerCount ?? 0 }, structural: false }
  }
  const bodyMarkers = reconcileDocumentBodyMarkerRevisions(before, after, oldState.bodyMarkers ?? [], tracking, { ...actor, protected: reviewOnly }, mapAnchor, ownedMarkerBlocks)
  const deletionsByBlock = new Map<string, DocumentNoteDeletionRevision[]>()
  for (const change of [...oldState.noteDeletions ?? [], ...deletedNotes]) {
    const items = deletionsByBlock.get(change.anchor.blockId) ?? []
    items.push(change); deletionsByBlock.set(change.anchor.blockId, items)
  }
  let noteDeletions = [...deletionsByBlock.values()].flatMap(items => items
    .sort((a, b) => compareDocumentBodyMarkerAnchors(a.anchor, b.anchor))).map(change => {
    const { anchor } = mapAnchor(change.anchor), target = newTargets.get(anchor.blockId), block = target && documentRevisionTargetBlock(after, target)
    if (!block || !sameDocumentBlockHost(target?.host, change.host) || !isDocumentTextBoundary(runText(block.runs), anchor.offset)) {
      throw new RangeError('注释删除修订的恢复宿主不能丢失或换到其他内容区。')
    }
    assertDocumentNoteReferenceBoundaryRank(documentNoteReferenceOffsets(block.runs), anchor.offset, anchor.noteReferenceCount)
    documentNoteBodyMarkerBoundaryCount(documentNoteBodyMarkerCollection(block)?.markers ?? [], anchor.offset, anchor.noteReferenceCount, anchor.bodyMarkerCount, false)
    return { ...change, anchor }
  })
  const liveNoteReferences = documentNoteReferenceRecords(after)
  const synchronizeArchive = (change: DocumentNoteDeletionRevision): DocumentNoteDeletionRevision => {
    const archive = change.archive, ownBlocks = new Set(archive.blockIds)
    const noteMoves = archive.revisions.noteMoves?.map(move => {
      const archivedSource = documentNoteRevisionArchivedBlock(after, move.from.blockId, noteDeletions)
      const from = ownBlocks.has(move.from.blockId) || archivedSource ? { ...move.from } : mapAnchor(move.from).anchor
      const sourceTarget = archivedSource?.target ?? newTargets.get(from.blockId)
      const sourceBlock = archivedSource?.block ?? (sourceTarget && documentRevisionTargetBlock(after, sourceTarget))
      if (!ownBlocks.has(from.blockId) && (!sourceBlock || !sameDocumentBlockHost(sourceTarget?.host, move.host)
        || !isDocumentTextBoundary(runText(sourceBlock.runs), from.offset))) throw new RangeError('归档注释移动的外部原位置已失效。')
      if (sourceBlock) {
        assertDocumentNoteReferenceBoundaryRank(documentNoteReferenceOffsets(sourceBlock.runs), from.offset, from.noteReferenceCount)
        documentNoteBodyMarkerBoundaryCount(documentNoteBodyMarkerCollection(sourceBlock)?.markers ?? [], from.offset,
          from.noteReferenceCount, from.bodyMarkerCount, false)
      }
      const reference = liveNoteReferences.find(entry => entry.kind === move.noteKind && entry.note.id === move.noteId)
      const root = move.noteKind === change.noteKind && move.noteId === change.noteId
      return { ...move, from, ...(root ? { blockId: change.anchor.blockId, referenceRunId: change.reference.id }
        : reference ? { blockId: reference.block.id, referenceRunId: reference.run.id } : {}) }
    })
    const notes = archive.revisions.notes?.map(note => note.noteKind === change.noteKind && note.noteId === change.noteId
      ? { ...note, blockId: change.anchor.blockId, referenceRunId: change.reference.id } : note)
    return { ...change, archive: { ...archive, revisions: { ...archive.revisions, noteMoves, notes,
      noteDeletions: archive.revisions.noteDeletions?.map(synchronizeArchive) } } }
  }
  // Retained moves can point outside their deleted graph. Later typing, CR
  // changes and renumbering must reach those coordinates before restoration.
  noteDeletions = noteDeletions.map(synchronizeArchive)
  const noteMoves: DocumentNoteMovementRevision[] = []
  if (noteMovement || oldState.noteMoves?.length) {
    const previousRefs = documentNoteReferenceRecords(before), currentRefs = documentNoteReferenceRecords(after)
    let movingExisting = false
    const consume = (move: DocumentNoteMovementRevision) => {
      const reference = currentRefs.find(entry => entry.kind === move.noteKind && entry.note.id === move.noteId)
      if (!reference?.point || reference.linked) {
        throw new RangeError('请先处理待审阅的注释移动，再移除其任一内容区或引用。')
      }
      const archived = documentNoteRevisionArchivedBlock(after, move.from.blockId, noteDeletions)
      // A newly removed graph retains its source before this transaction.
      // Text hints from its removed paragraphs must not edit that archive.
      const from = archived ? { ...move.from } : mapAnchor(move.from).anchor
      const target = archived?.target ?? newTargets.get(from.blockId), block = archived?.block ?? (target && documentRevisionTargetBlock(after, target))
      if (!block || !sameDocumentBlockHost(target?.host, move.host) || !isDocumentTextBoundary(runText(block.runs), from.offset)) {
        throw new RangeError('注释移动的原位置不能丢失或切换内容区。')
      }
      assertDocumentNoteReferenceBoundaryRank(documentNoteReferenceOffsets(block.runs), from.offset, from.noteReferenceCount)
      documentNoteBodyMarkerBoundaryCount(documentNoteBodyMarkerCollection(block)?.markers ?? [], from.offset, from.noteReferenceCount, from.bodyMarkerCount, false)
      if (noteMovement?.noteKind === move.noteKind && noteMovement.noteId === move.noteId
        && from.blockId === reference.block.id && from.offset === reference.offset && sameDocumentBlockHost(move.host, reference.host)) {
        const references = documentNoteReferenceOffsets(reference.block.runs), rank = references.findIndex(entry => entry.runId === reference.run.id)
        const body = documentNoteBodyMarkerBoundaryCount(documentNoteBodyMarkerCollection(reference.block)?.markers ?? [], reference.offset, rank, undefined, true)
        if (from.noteReferenceCount === rank && from.bodyMarkerCount === body) return
      }
      const next = { ...move, from, blockId: reference.block.id, referenceRunId: reference.run.id }
      documentNoteMovementReference(after, next, currentRefs)
      noteMoves.push(next)
    }
    for (const move of oldState.noteMoves ?? []) {
      documentNoteMovementReference(before, move, previousRefs)
      if (noteMovement?.noteKind === move.noteKind && noteMovement.noteId === move.noteId) {
        if ((move.authorId ?? move.author) !== actor.userId) throw new Error('请先处理其他作者尚待接受的注释移动。')
        movingExisting = true
      }
      consume(move)
    }
    if (tracking && noteMovement && !movedInsertion && !movingExisting) {
      const reference = currentRefs.find(entry => entry.kind === noteMovement.noteKind && entry.note.id === noteMovement.noteId)!
      consume({ ...noteMovement, id: documentId('revision'), blockId: reference.block.id, referenceRunId: reference.run.id,
        author: actor.author || actor.userId, authorId: actor.userId, date })
    }
  }
  if (reviewOnly && !noteReviewProof) {
    for (const change of oldState.bodyMarkers ?? []) if (change.kind === DocRevisionKind.Insertion
      && (change.authorId ?? change.author) !== actor.userId && !bodyMarkers.some(current => current.id === change.id)) throw new Error(DOCUMENT_REVIEW_ONLY_ERROR)
    const markerPairs = new Map<DocumentBlock, DocumentBlock>()
    const explicitHosts = new Set<string>()
    for (const target of oldTargets.values()) {
      if (target.host?.kind !== DocHostKind.Note) continue
      const block = documentRevisionTargetBlock(before, target)
      if (block?.metadata.officeNoteBodyMarkers !== undefined) explicitHosts.add(documentBlockHostId(target.host))
    }
    for (const [id, target] of newTargets) {
      const previousTarget = oldTargets.get(id)
      if (target.host?.kind !== DocHostKind.Note || !previousTarget) continue
      const previous = documentRevisionTargetBlock(before, previousTarget), block = documentRevisionTargetBlock(after, target)
      if (previous && block && explicitHosts.has(documentBlockHostId(target.host))
        && !equivalentModelData(previous.metadata.officeNoteBodyMarkers, block.metadata.officeNoteBodyMarkers)) markerPairs.set(previous, block)
    }
    const formatPairs = new Map<DocumentBlock, DocumentBlock>()
    const formattingLocked = ['1', 'true', 'on'].includes(nativeDocumentReviewProtection(protectionBase)?.formatting ?? '')
    for (const [id, target] of newTargets) {
      const previousTarget = oldTargets.get(id)
      if (!previousTarget || !sameDocumentBlockHost(previousTarget.host, target.host)) continue
      const previous = documentRevisionTargetBlock(before, previousTarget), block = documentRevisionTargetBlock(after, target)
      if (!previous || !block || !supportsDocumentParagraphFormatRevision(previous) || !supportsDocumentParagraphFormatRevision(block)
        || equivalentModelData(documentParagraphFormat(previous), documentParagraphFormat(block))) continue
      const pending = oldState.paragraphFormats?.find(change => change.blockId === id)
      if (formattingLocked || pending && (pending.authorId ?? pending.author) !== actor.userId) throw new Error(DOCUMENT_REVIEW_ONLY_ERROR)
      formatPairs.set(previous, block); htmlInvalidated.add(block)
    }
    assertProtectedDocumentContent(protectionBase, after, runPairs, htmlInvalidated, markerPairs, formatPairs)
  }
  const archivedRowFormats = new Set(tableRows.flatMap(change => change.kind === DocRevisionKind.Deletion
    ? change.paragraphFormats?.map(format => format.id) ?? [] : []))
  for (const change of tableDeletions) for (const format of change.paragraphFormats ?? []) archivedRowFormats.add(format.id)
  const paragraphFormats = reconcileDocumentParagraphFormats(before, after,
    oldState.paragraphFormats?.filter(change => !archivedRowFormats.has(change.id)) ?? [], tracking, actor)
  setDocumentRevisionState(after, { ...state, changes, paragraphs: paragraphs.length ? [...paragraphs] : undefined, paragraphFormats: paragraphFormats.length ? paragraphFormats : undefined,
    tableRows: tableRows.length ? tableRows : undefined,
    tableDeletions: tableDeletions.length ? tableDeletions : undefined,
    tableFormats: tableFormats.length ? tableFormats : undefined,
    unresolved: oldState.unresolved, notes: notes.length ? notes : undefined,
    noteDeletions: noteDeletions.length ? noteDeletions : undefined, noteMoves: noteMoves.length ? noteMoves : undefined,
    bodyMarkers: bodyMarkers.length ? bodyMarkers : undefined })
  if (reviewOnly) noteDocumentReviewProtectionReconciled(protectionBase, after)
}
