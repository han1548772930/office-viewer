import { DocNoteKind, DocRevisionKind } from '../../../domain/document-kinds'
import type { DocumentBlock, DocumentModel } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { documentBlockHostId, sameDocumentBlockHost, type DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import { collapsedSelection, documentId, findDocumentBlock, orderedSelection, runText, runsForTarget, tableForBlock, textTargets, type DocumentRun, type DocumentSelection } from '../model/document-model'
import { documentTableGrid } from '../model/document-table-grid'
import { documentParagraphRevisionGroups, documentParagraphRevisionLayout, documentSupportsParagraphRevisions, projectDocumentParagraphRevisions,
  refreshDocumentParagraphRevisionWordCount, type DocumentDeletedParagraphRevision, type DocumentParagraphRevision } from '../model/document-paragraph-revisions'
import { documentRevisionInlineText, documentRevisionState, documentPendingRevisionCount, documentRevisionTargets, documentRevisionTargetBlock, markDocumentRevisionDecision, rebaseDocumentRevisionsForEdit,
  setDocumentRevisionState, sortDocumentRevisions, type DocumentTrackedRevision } from '../model/document-revisions'
import { documentNoteRevisionReference, type DocumentNoteInsertionRevision } from '../model/document-note-revisions'
import { documentNoteDeletionText } from '../model/document-note-deletions'
import { documentNoteRevisionArchivedBlock, documentNoteRevisionArchivedMovements, documentNoteRevisionArchivedInsertions, documentNoteRevisionArchiveOwnerForRevision, documentNoteRevisionArchiveOwners } from '../model/document-note-revision-archives'
import { documentNoteInsertionMovementDependencies, documentNoteInsertionReviewDestination, resolveDocumentNoteInsertions } from './document-review-note-insertions'
import { documentBodyMarkerRevisionAsAnchor, projectDocumentBodyMarkerMarkup, rebaseDocumentBodyMarkerReviewAnchors, resolveDocumentBodyMarkerRevisions } from './document-review-body-markers'
import { documentNoteDeletionAsAnchor, projectDocumentNoteDeletionMarkup,
  rebaseDocumentNoteDeletionReviewAnchors, resolveDocumentNoteDeletions, withRestoredDocumentNoteRevisionArchives } from './document-review-note-deletions'
import { documentNoteMoveOrigin, documentNoteMoveNavigationOrigin, documentNoteMoveOriginInspectionModel, documentNoteMoveDestination, rebaseDocumentNoteMoveReviewAnchors,
  documentNoteMoveReviewDestination, resolveDocumentNoteMovements } from './document-review-note-movements'
import { documentNoteMovementReference } from '../model/document-note-movements'
import { documentNoteDeletionPermissionTargets, documentNoteMovementPermissionTargets, documentNotePermissionTargets } from '../permissions/document-note-permissions'
import { assertDocumentReviewUnlocked, hasEnforcedNativeDocumentProtection, isDocumentReviewOnly, nativeDocumentReviewPasswordRequired,
  nativeDocumentProtectionAllows, nativeDocumentReviewProtection, setNativeDocumentReviewProtection } from '../model/document-review-protection'
import { assertDocumentPermission, permissionTargetsForBlock, permissionTargetsForChangedParagraphRevisions, permissionTargetsForParagraphRevision,
  permissionTargetsForDeletedTableRevision, permissionTargetsForTableFormatRevision, permissionTargetsForTableRowRevision,
  type DocumentPermissionContext } from '../permissions/document-permissions'
import { replaceSelectionText } from './document-text-replacement'
import { assertDocumentTextSelectionEditable } from './document-text-formatting'
import { applyDocumentBlockHostModel, documentModelForStoredBlockHost } from './document-block-host'
import { applyDocumentParagraphFormat, type DocumentParagraphFormatRevision } from '../model/document-paragraph-format-revisions'
import { assertDocumentTableRowReviewAllowed, documentTableRowReviewLocation,
  markDocumentTableRowRevisions, rejectDocumentTableRowRevisions } from './document-review-table-rows'
import { documentTableFormatMatchesSelection, documentTableFormatReviewLocation, restoreDocumentTableFormats } from './document-review-table-formats'
import { assertArchivedRowPictureOwners, documentArchivedTableParagraphs, documentArchivedTableRowBlocks, documentTablePhysicalRowBlocks, type DocumentDeletedTableRowRevision } from '../model/document-table-row-revisions'
import { decideDeletedTableRow, documentDeletedTableLocation, documentDeletedTableParagraphs, documentDeletedTableRowMarkId,
  type DocumentDeletedTableRevision } from '../model/document-deleted-tables'

export type DocumentRevisionDecision = 'accept' | 'reject'
export type DocumentRevisionPreviewMode = 'original' | 'final' | 'markup'
export type DocumentRevisionScope = { id: string } | { selection: DocumentSelection; host?: DocumentAuxiliaryBlockHost } | { all: true }
export interface DocumentRevisionInfo {
  id: string
  kind: DocumentTrackedRevision['kind'] | 'formatting'
  scope?: 'paragraph' | 'paragraphFormat' | 'tableFormat' | 'tableRow' | 'tableDeletion' | 'note' | 'noteMove' | 'bodyMarker'
  author: string
  authorId?: string
  date?: string
  text: string
  selection: DocumentSelection
  host?: DocumentAuxiliaryBlockHost
  moveOrigin?: DocumentSelection
  moveOriginHost?: DocumentAuxiliaryBlockHost
  editable: boolean
}
export interface DocumentReviewState {
  /** Native review-only protection takes precedence over the session and global preferences. */
  tracking: boolean
  globalTracking: boolean
  localTracking: boolean | null
  nativeProtection: { mode?: string; enforced: boolean; reviewOnly: boolean; passwordRequired: boolean }
  items: DocumentRevisionInfo[]
  unresolved: number
}
export interface DocumentRevisionDecisionResult { resolved: string[] }

type Lookup = ReturnType<typeof documentRevisionTargets>
function range(targets: Lookup, change: DocumentTrackedRevision): DocumentSelection | undefined {
  const target = targets.get(change.blockId)
  if (!target) return
  const { host: _host, ...point } = target
  return { anchor: { ...point, offset: change.startOffset }, focus: { ...point, offset: change.endOffset } }
}

function paragraphSelection(model: DocumentModel, targets: Lookup, change: DocumentParagraphRevision): DocumentSelection | undefined {
  const target = targets.get(change.kind === DocRevisionKind.Insertion ? change.blockId : change.beforeBlockId)
  const block = target && documentRevisionTargetBlock(model, target)
  if (!block) return undefined
  const { host: _host, ...point } = target!
  const anchor = { ...point, offset: 0 }
  return { anchor, focus: { ...anchor, offset: change.kind === DocRevisionKind.Insertion ? runText(block.runs).length : 0 } }
}

function paragraphFormatAnchor(model: DocumentModel, change: DocumentParagraphFormatRevision): DocumentTrackedRevision {
  const target = documentRevisionTargets(model).get(change.blockId), block = target && documentRevisionTargetBlock(model, target)
  if (!block) throw new RangeError('段落格式修订的宿主已失效。')
  const length = runText(block.runs).length
  const common = { id: change.id, blockId: change.blockId, author: change.author, startOffset: 0, endOffset: length }
  return length ? { ...common, kind: 'insertion' } : { ...common, kind: 'deletion', runs: [] }
}

function restoreParagraphFormats(model: DocumentModel, changes: readonly DocumentParagraphFormatRevision[]): void {
  for (const change of changes) {
    const target = documentRevisionTargets(model).get(change.blockId)
    if (!target) throw new RangeError('段落格式修订的宿主已失效。')
    const scoped = target.host ? documentModelForStoredBlockHost(model, target.host) : model
    const block = documentRevisionTargetBlock(scoped, documentRevisionTargets(scoped).get(change.blockId)!)
    if (!block) throw new RangeError('段落格式修订的段落已失效。')
    applyDocumentParagraphFormat(block, change.before)
    if (target.host) applyDocumentBlockHostModel(model, target.host, scoped, { stored: true })
  }
}

export function setDocumentRevisionTracking(model: DocumentModel, enabled: boolean, permission: DocumentPermissionContext): void {
  assertDocumentReviewUnlocked(model)
  if (typeof enabled !== 'boolean') throw new TypeError('修订开关必须为布尔值。')
  assertDocumentPermission(model.permissionRules ?? [], permission, 'edit')
  const state = documentRevisionState(model)
  if (enabled !== state.tracking) setDocumentRevisionState(model, { ...state, tracking: enabled })
}

export function readDocumentReview(model: DocumentModel, permission: DocumentPermissionContext, showUnresolved: boolean,
  trackingOverride?: boolean): DocumentReviewState {
  assertDocumentPermission(model.permissionRules ?? [], permission, 'view')
  const state = documentRevisionState(model), targets = documentRevisionTargets(model)
  const protection = nativeDocumentReviewProtection(model), reviewOnly = isDocumentReviewOnly(model)
  const items: DocumentRevisionInfo[] = []
  const visibility = new Map<string, { view: boolean; edit: boolean }>()
  for (const change of state.changes) {
    let access = visibility.get(change.blockId)
    if (!access) {
      const blockTargets = permissionTargetsForBlock(model, change.blockId)
      access = { view: false, edit: false }
      try { assertDocumentPermission(model.permissionRules ?? [], permission, 'view', blockTargets); access.view = true } catch { /* Protected paragraph. */ }
      if (access.view) try { assertDocumentPermission(model.permissionRules ?? [], permission, 'edit', blockTargets); access.edit = true } catch { /* Read-only paragraph. */ }
      visibility.set(change.blockId, access)
    }
    if (!access.view) continue
    const target = targets.get(change.blockId), selection = range(targets, change), block = target && documentRevisionTargetBlock(model, target)
    if (!selection || !block) continue
    const text = revisionText(change, block.runs)
    const { id, kind, author, authorId, date } = change
    items.push({ id, kind, author, authorId, date, text, selection, ...(target?.host ? { host: cloneModel(target.host) } : {}),
      editable: nativeDocumentProtectionAllows(model, 'changeTracking') && access.edit })
  }
  for (const change of state.paragraphFormats ?? []) {
    const blockTargets = permissionTargetsForBlock(model, change.blockId)
    try { assertDocumentPermission(model.permissionRules ?? [], permission, 'view', blockTargets) } catch { continue }
    let editable = false
    try { assertDocumentPermission(model.permissionRules ?? [], permission, 'edit', blockTargets); editable = true } catch { /* Read-only paragraph. */ }
    const selection = range(targets, paragraphFormatAnchor(model, change)), target = targets.get(change.blockId)
    const block = target && documentRevisionTargetBlock(model, target)
    if (!selection || !block) continue
    items.push({ id: change.id, kind: 'formatting', scope: 'paragraphFormat', author: change.author,
      authorId: change.authorId, date: change.date, text: runText(block.runs), selection,
      ...(target?.host ? { host: cloneModel(target.host) } : {}),
      editable: nativeDocumentProtectionAllows(model, 'changeTracking') && editable })
  }
  for (const change of state.tableRows ?? []) {
    const blockTargets = permissionTargetsForTableRowRevision(model, change)
    try { assertDocumentPermission(model.permissionRules ?? [], permission, 'view', blockTargets) } catch { continue }
    let editable = false
    try { assertDocumentTableRowReviewAllowed(model, change, permission, 'accept'); editable = true } catch { /* Read-only row. */ }
    const { selection, host, blocks } = documentTableRowReviewLocation(model, change)
    const location = { selection, ...(host ? { host: cloneModel(host) } : {}), editable: nativeDocumentProtectionAllows(model, 'changeTracking') && editable }
    items.push({ id: change.id, kind: change.kind, scope: 'tableRow', author: change.author, authorId: change.authorId,
      date: change.date, text: blocks.map(block => runText(block.runs)).join('\n'), ...location })
    if (change.kind === DocRevisionKind.Deletion && (change.children?.length || change.paragraphFormats?.length)) {
      const retained = new Map(blocks.map(block => [block.id, block]))
      for (const child of change.children ?? []) {
        const { id, kind, author, authorId, date } = child
        const block = retained.get(child.blockId)
        if (block) items.push({ id, kind, author, authorId, date, text: revisionText(child, block.runs), ...location })
      }
      for (const { id, kind, author, authorId, date, blockId } of change.paragraphFormats ?? []) {
        const block = retained.get(blockId)
        if (block) items.push({ id, kind, scope: 'paragraphFormat', author, authorId, date, text: runText(block.runs), ...location })
      }
    }
  }
  for (const change of state.tableDeletions ?? []) {
    const { selection } = deletedTableSelection(model, change)
    const add = (id: string, mark: typeof change.rows[number], rows: ReturnType<typeof documentDeletedTableParagraphs>, row?: number) => {
      const targets = permissionTargetsForDeletedTableRevision(model, change, row)
      try { assertDocumentPermission(model.permissionRules ?? [], permission, 'view', targets) } catch { return }
      let editable = false
      try { assertDocumentPermission(model.permissionRules ?? [], permission, 'edit', targets); editable = true } catch { /* Read-only table. */ }
      const location = { selection, ...(change.host ? { host: cloneModel(change.host) } : {}),
        editable: nativeDocumentProtectionAllows(model, 'changeTracking') && editable }
      items.push({ id, kind: 'deletion', scope: row === undefined ? 'tableDeletion' : 'tableRow',
        author: mark.author, authorId: mark.authorId, date: mark.date,
        text: rows.map(paragraph => runText(paragraph.runs)).join('\n'), ...location })
      return location
    }
    add(change.id, change.rows[0]!, documentDeletedTableParagraphs(change.block))
    const grid = documentTableGrid(tableForBlock(change.block)!)
    const text = new Map<string, DocumentTrackedRevision[]>()
    for (const child of change.changes ?? []) {
      const group = text.get(child.blockId)
      if (group) group.push(child)
      else text.set(child.blockId, [child])
    }
    const formats = new Map(change.paragraphFormats?.map(format => [format.blockId, format]))
    for (const [row, mark] of change.rows.entries()) {
      const paragraphs = documentArchivedTableParagraphs(documentTablePhysicalRowBlocks(grid, row))
      const location = add(documentDeletedTableRowMarkId(change, mark), mark, paragraphs, row)
      if (!location) continue
      for (const paragraph of paragraphs) {
        for (const child of text.get(paragraph.id) ?? []) {
          const { id, kind, author, authorId, date } = child
          items.push({ id, kind, author, authorId, date, text: revisionText(child, paragraph.runs), ...location })
        }
        const format = formats.get(paragraph.id)
        if (format) {
          const { id, kind, author, authorId, date } = format
          items.push({ id, kind, scope: 'paragraphFormat', author, authorId, date, text: runText(paragraph.runs), ...location })
        }
      }
    }
  }
  for (const change of state.tableFormats ?? []) {
    const targets = permissionTargetsForTableFormatRevision(model, change)
    try { assertDocumentPermission(model.permissionRules ?? [], permission, 'view', targets) } catch { continue }
    let editable = false
    try { assertDocumentPermission(model.permissionRules ?? [], permission, 'edit', targets); editable = true } catch { /* Read-only table. */ }
    const { selection, host } = documentTableFormatReviewLocation(model, change)
    const labels = { table: '表格属性', grid: '表格列宽', row: '表格行属性', cell: '单元格属性' }
    items.push({ id: change.id, kind: 'formatting', scope: 'tableFormat', author: change.author, authorId: change.authorId, date: change.date,
      text: labels[change.scope ?? 'table'], selection, ...(host ? { host: cloneModel(host) } : {}), editable: nativeDocumentProtectionAllows(model, 'changeTracking') && editable })
  }
  for (const change of state.paragraphs ?? []) {
    const blockTargets = permissionTargetsForParagraphRevision(model, change)
    try { assertDocumentPermission(model.permissionRules ?? [], permission, 'view', blockTargets) } catch { continue }
    let editable = false
    try { assertDocumentPermission(model.permissionRules ?? [], permission, 'edit', blockTargets); editable = true } catch { /* Read-only paragraph. */ }
    const selection = paragraphSelection(model, targets, change)
    if (!selection) continue
    const target = targets.get(change.kind === DocRevisionKind.Insertion ? change.blockId : change.beforeBlockId)
    const block = change.kind === DocRevisionKind.Deletion ? change.block : target && documentRevisionTargetBlock(model, target)
    if (!block) continue
    const { id, kind, author, authorId, date } = change
    const location = { selection, ...(target?.host ? { host: cloneModel(target.host) } : {}),
      editable: nativeDocumentProtectionAllows(model, 'changeTracking') && editable }
    items.push({ id, kind, scope: 'paragraph', author, authorId, date, text: runText(block.runs), ...location })
    if (change.kind === DocRevisionKind.Deletion) for (const child of change.children ?? []) {
      const { id, kind, author, authorId, date } = child
      items.push({ id, kind, author, authorId, date, text: revisionText(child, block.runs), ...location })
    }
  }
  for (const owner of documentNoteRevisionArchiveOwners(state.noteDeletions ?? [])) {
    for (const change of owner.deletion.archive.revisions.paragraphFormats ?? []) {
      const blockTargets = documentNoteDeletionPermissionTargets(model, owner.root)
      try { assertDocumentPermission(model.permissionRules ?? [], permission, 'view', blockTargets) } catch { continue }
      const archived = documentNoteRevisionArchivedBlock(model, change.blockId)
      if (!archived) throw new RangeError('归档段落格式修订的宿主已失效。')
      const anchor = documentNoteDeletionAsAnchor(model, owner.root), selection = range(targets, anchor)
      if (!selection) continue
      let editable = false
      try { assertDocumentPermission(model.permissionRules ?? [], permission, 'edit', blockTargets); editable = true } catch { /* Protected archive. */ }
      items.push({ id: change.id, kind: 'formatting', scope: 'paragraphFormat', author: change.author,
        authorId: change.authorId, date: change.date, text: runText(archived.block.runs), selection,
        ...(owner.root.host ? { host: cloneModel(owner.root.host) } : {}),
        editable: nativeDocumentProtectionAllows(model, 'changeTracking') && editable })
    }
  }
  const insertions = [...(state.notes ?? []).map(change => ({ change, archived: undefined })),
    ...documentNoteRevisionArchivedInsertions(model).map(archived => ({ change: archived.insertion, archived }))]
  for (const { change, archived } of insertions) {
    const blockTargets = archived ? documentNoteDeletionPermissionTargets(model, archived.root) : documentNotePermissionTargets(model, change.noteKind, change.noteId)
    try { assertDocumentPermission(model.permissionRules ?? [], permission, 'view', blockTargets) } catch { continue }
    let editable = false
    try { assertDocumentPermission(model.permissionRules ?? [], permission, 'edit', blockTargets); editable = true } catch { /* Protected note graph. */ }
    const destination = documentNoteInsertionReviewDestination(model, change, archived), selection = range(targets, destination.anchor)
    if (!selection) continue
    items.push({ id: change.id, kind: 'insertion', scope: 'note', author: change.author, authorId: change.authorId,
      date: change.date, text: destination.note.text, selection, ...(destination.host ? { host: cloneModel(destination.host) } : {}),
      editable: nativeDocumentProtectionAllows(model, 'changeTracking') && editable })
  }
  for (const change of state.noteDeletions ?? []) {
    const anchor = documentNoteDeletionAsAnchor(model, change), selection = range(targets, anchor)
    if (!selection) continue
    const blockTargets = documentNoteDeletionPermissionTargets(model, change)
    try { assertDocumentPermission(model.permissionRules ?? [], permission, 'view', blockTargets) } catch { continue }
    let editable = false
    try { assertDocumentPermission(model.permissionRules ?? [], permission, 'edit', blockTargets); editable = true } catch { /* Protected deleted note. */ }
    items.push({ id: change.id, kind: 'deletion', scope: 'note', author: change.author, authorId: change.authorId,
      date: change.date, text: documentNoteDeletionText(change), selection, ...(change.host ? { host: cloneModel(change.host) } : {}),
      editable: nativeDocumentProtectionAllows(model, 'changeTracking') && editable })
  }
  const movements = [...(state.noteMoves ?? []).map(move => ({ move, archived: undefined })),
    ...documentNoteRevisionArchivedMovements(model).map(archived => ({ move: archived.move, archived }))]
  for (const { move, archived } of movements) {
    const blockTargets = documentNoteMovementPermissionTargets(model, move)
    try { assertDocumentPermission(model.permissionRules ?? [], permission, 'view', blockTargets) } catch { continue }
    let editable = false
    try { assertDocumentPermission(model.permissionRules ?? [], permission, 'edit', blockTargets); editable = true } catch { /* Protected move endpoint. */ }
    const originAnchor = documentNoteMoveNavigationOrigin(model, move)
    const destinationInfo = documentNoteMoveReviewDestination(model, move, archived)
    const origin = range(targets, originAnchor), destination = range(targets, destinationInfo.anchor)
    if (!origin || !destination) continue
    items.push({ id: move.id, kind: 'insertion', scope: 'noteMove', author: move.author, authorId: move.authorId, date: move.date,
      text: destinationInfo.note.text, selection: destination, moveOrigin: origin,
      ...(destinationInfo.host ? { host: cloneModel(destinationInfo.host) } : {}),
      ...(targets.get(originAnchor.blockId)?.host ? { moveOriginHost: cloneModel(targets.get(originAnchor.blockId)!.host!) } : {}),
      editable: nativeDocumentProtectionAllows(model, 'changeTracking') && editable })
  }
  for (const change of state.bodyMarkers ?? []) {
    const anchor = documentBodyMarkerRevisionAsAnchor(model, change), selection = range(targets, anchor), target = targets.get(anchor.blockId)
    const blockTargets = documentNotePermissionTargets(model, change.noteKind, change.noteId)
    try { assertDocumentPermission(model.permissionRules ?? [], permission, 'view', blockTargets) } catch { continue }
    let editable = false
    try { assertDocumentPermission(model.permissionRules ?? [], permission, 'edit', blockTargets); editable = true } catch { /* Protected note. */ }
    if (!selection) continue
    items.push({ id: change.id, kind: change.kind, scope: 'bodyMarker', author: change.author, authorId: change.authorId, date: change.date,
      text: change.noteKind === DocNoteKind.Footnote ? '脚注正文标记' : '尾注正文标记', selection, ...(target?.host ? { host: cloneModel(target.host) } : {}),
      editable: nativeDocumentProtectionAllows(model, 'changeTracking') && editable })
  }
  if (state.paragraphs?.length || state.paragraphFormats?.length || state.tableFormats?.length || state.tableRows?.length
    || state.tableDeletions?.length || state.notes?.length || state.noteDeletions?.length || state.noteMoves?.length || state.bodyMarkers?.length || items.some(item => item.host)) {
    const indices = new Map([...targets.keys()].map((id, index) => [id, index]))
    const sequence = ({ selection }: DocumentRevisionInfo) => indices.get(selection.anchor.cellBlockId ?? selection.anchor.blockId) ?? -1
    items.sort((a, b) => sequence(a) - sequence(b) || a.selection.anchor.offset - b.selection.anchor.offset
      || Number(b.scope === 'paragraph' && b.kind === DocRevisionKind.Deletion) - Number(a.scope === 'paragraph' && a.kind === DocRevisionKind.Deletion))
  }
  return { tracking: reviewOnly || (trackingOverride ?? state.tracking), globalTracking: state.tracking, localTracking: trackingOverride ?? null,
    nativeProtection: { mode: protection?.edit, enforced: hasEnforcedNativeDocumentProtection(protection), reviewOnly,
      passwordRequired: hasEnforcedNativeDocumentProtection(protection) && nativeDocumentReviewPasswordRequired(protection) }, items, unresolved: showUnresolved ? state.unresolved.length : 0 }
}

function revisionText(change: DocumentTrackedRevision, runs: readonly DocumentRun[]): string {
  return change.kind === DocRevisionKind.Deletion ? runText(change.runs) : runText(runs).slice(change.startOffset, change.endOffset)
}

function selectedNoteInsertions(model: DocumentModel, targets: Lookup, changes: readonly DocumentNoteInsertionRevision[], scope: DocumentRevisionScope): DocumentNoteInsertionRevision[] {
  if ('all' in scope && scope.all) return [...changes]
  if ('id' in scope) return changes.filter(change => change.id === scope.id)
  const anchors: DocumentTrackedRevision[] = changes.map(change => {
    const reference = documentNoteRevisionReference(model, change)
    const common = { id: change.id, blockId: reference.block.id, author: change.author, startOffset: reference.offset,
      endOffset: reference.offset + reference.run.text.length }
    return reference.run.text ? { ...common, kind: 'insertion' } : { ...common, kind: 'deletion', runs: [] }
  })
  const selected = new Set(selectedDocumentRevisions(model, targets, anchors, scope).map(change => change.id))
  return changes.filter(change => selected.has(change.id))
}

function selectedDocumentRevisions(model: DocumentModel, targets: Lookup, changes: readonly DocumentTrackedRevision[], scope: DocumentRevisionScope): DocumentTrackedRevision[] {
  if ('all' in scope && scope.all === true) return [...changes]
  if ('id' in scope) return changes.filter(change => change.id === scope.id)
  if (!('selection' in scope)) throw new TypeError('缺少修订范围。')
  const scoped = scope.host ? documentModelForStoredBlockHost(model, scope.host) : model
  const { start, end } = orderedSelection(scoped, scope.selection)
  const order = new Map([...targets.keys()].map((id, index) => [id, index]))
  const first = order.get(start.cellBlockId ?? start.blockId), last = order.get(end.cellBlockId ?? end.blockId)
  if (first === undefined || last === undefined || first > last) throw new RangeError('修订选区已失效。')
  return changes.filter(change => {
    if (!sameDocumentBlockHost(targets.get(change.blockId)?.host, scope.host)) return false
    const index = order.get(change.blockId)
    if (index === undefined || first > index || last < index) return false
    const from = first === index ? start.offset : 0, to = last === index ? end.offset : Number.MAX_SAFE_INTEGER
    if (change.kind === DocRevisionKind.Deletion) return from <= change.startOffset && to >= change.startOffset
    if (from === to) return change.startOffset <= from && from < change.endOffset
    return change.startOffset < to && change.endOffset > from
  })
}

function selectedParagraphRevisions(model: DocumentModel, targets: Lookup, revisions: readonly DocumentParagraphRevision[], scope: DocumentRevisionScope): DocumentParagraphRevision[] {
  if ('all' in scope && scope.all === true) return [...revisions]
  if ('id' in scope) return revisions.filter(change => change.id === scope.id)
  if (!('selection' in scope) || !revisions.length) return []
  const order = new Map([...targets.keys()].map((id, index) => [id, index]))
  const { start, end } = orderedSelection(scope.host ? documentModelForStoredBlockHost(model, scope.host) : model, scope.selection)
  const first = order.get(start.cellBlockId ?? start.blockId), last = order.get(end.cellBlockId ?? end.blockId)
  if (first === undefined || last === undefined || first > last) throw new RangeError('修订选区已失效。')
  return revisions.filter(change => {
    if (!sameDocumentBlockHost(targets.get(change.kind === DocRevisionKind.Insertion ? change.blockId : change.beforeBlockId)?.host, scope.host)) return false
    const target = paragraphSelection(model, targets, change)
    const index = target && order.get(target.anchor.blockId)
    if (index === undefined || index < first || index > last) return false
    return (first !== index || start.offset <= target!.focus.offset) && (last !== index || end.offset >= target!.anchor.offset)
  })
}

function rejectSelected(model: DocumentModel, changes: readonly DocumentTrackedRevision[], selected: ReadonlySet<string>,
  projection?: 'original' | 'markup'): DocumentTrackedRevision[] {
  const targets = documentRevisionTargets(model)
  const blocks = new Map<string, DocumentTrackedRevision[]>()
  for (const change of changes) {
    const block = blocks.get(change.blockId) ?? []
    block.push(change); blocks.set(change.blockId, block)
  }
  for (const block of blocks.values()) {
    let pending = sortDocumentRevisions([...block])
    const target = targets.get(block[0]!.blockId), scoped = target?.host ? documentModelForStoredBlockHost(model, target.host) : model
    if (target?.host) {
      const ownTargets = documentRevisionTargets(scoped), state = documentRevisionState(model)
      setDocumentRevisionState(scoped, { ...state, changes: state.changes.filter(change => ownTargets.has(change.blockId)),
        paragraphFormats: state.paragraphFormats?.filter(change => ownTargets.has(change.blockId)),
        paragraphs: state.paragraphs?.filter(change => ownTargets.has(change.kind === DocRevisionKind.Insertion ? change.blockId : change.beforeBlockId)) })
    }
    for (const id of [...pending].reverse().filter(change => selected.has(change.id)).map(change => change.id)) {
      const index = pending.findIndex(change => change.id === id)
      const change = pending[index]
      if (!change) throw new Error('修订的位置已改变。')
      const selection = range(targets, change)
      if (!selection) throw new RangeError('修订的段落已失效。')
      const runs = change.kind === DocRevisionKind.Deletion ? cloneModel(change.runs).map(run => ({ ...run, id: documentId('run'),
        text: documentRevisionInlineText(run.text), ...(projection === 'markup' ? { strike: true } : {}) })) : undefined
      const replacement = runs ? runText(runs) : ''
      const sourceNoteRanks = change.startNoteReferenceCount === undefined && change.endNoteReferenceCount === undefined ? undefined
        : { start: change.startNoteReferenceCount ?? 0, end: change.endNoteReferenceCount ?? change.startNoteReferenceCount ?? 0 }
      replaceSelectionText(scoped, selection, replacement, undefined, {
        ...(projection ? { cacheUpdate: true } : {}), ...(sourceNoteRanks ? { sourceNoteRanks } : {}),
        ...(change.startBodyMarkerCount === undefined ? {} : { sourceBodyMarkerCounts: {
          start: change.startBodyMarkerCount, end: change.endBodyMarkerCount ?? change.startBodyMarkerCount,
        } }),
      }, runs)
      const edit = {
        beforeStart: change.startOffset, beforeEnd: change.endOffset,
        afterStart: change.startOffset, afterEnd: change.startOffset + replacement.length,
        startNoteReferenceCount: sourceNoteRanks?.start, endNoteReferenceCount: sourceNoteRanks?.end,
        startBodyMarkerCount: change.startBodyMarkerCount, endBodyMarkerCount: change.endBodyMarkerCount,
      }
      rebaseDocumentBodyMarkerReviewAnchors(model, change.blockId, edit)
      rebaseDocumentNoteDeletionReviewAnchors(model, change.blockId, edit)
      rebaseDocumentNoteMoveReviewAnchors(model, change.blockId, edit)
      pending = sortDocumentRevisions(rebaseDocumentRevisionsForEdit(pending, edit, index).filter(candidate => candidate.id !== id))
    }
    if (target?.host && block.some(change => selected.has(change.id))) applyDocumentBlockHostModel(model, target.host, scoped, { stored: true })
    blocks.set(block[0]!.blockId, pending)
  }
  return [...blocks.values()].flat()
}

function rejectArchivedParagraphText(model: DocumentModel, owner: DocumentDeletedParagraphRevision, selected: ReadonlySet<string>,
  projection?: 'original' | 'markup'): DocumentDeletedParagraphRevision {
  const isolated: DocumentModel = { kind: 'document', name: model.name, page: model.page, modified: false, wordCount: 0,
    defaultStyle: model.defaultStyle, blocks: [cloneModel(owner.block)] }
  const children = rejectSelected(isolated, owner.children ?? [], selected, projection)
  const { children: _previous, ...retained } = owner
  return { ...retained, block: isolated.blocks[0]!, ...(children.length ? { children } : {}) }
}

function rejectArchivedTableRowText(model: DocumentModel, owner: DocumentDeletedTableRowRevision, selected: ReadonlySet<string>,
  projection?: 'original' | 'markup'): DocumentDeletedTableRowRevision {
  const retained = cloneModel(owner)
  const isolated: DocumentModel = { kind: 'document', name: model.name, page: model.page, modified: false, wordCount: 0,
    defaultStyle: model.defaultStyle, blocks: documentArchivedTableRowBlocks(retained) }
  const children = rejectSelected(isolated, retained.children ?? [], selected, projection)
  if (children.length) retained.children = children
  else delete retained.children
  return retained
}

function decideArchivedTableRowFormats(owner: DocumentDeletedTableRowRevision, selected: ReadonlySet<string>,
  decision: DocumentRevisionDecision): DocumentDeletedTableRowRevision {
  const retained = cloneModel(owner)
  const blocks = new Map(documentArchivedTableParagraphs(documentArchivedTableRowBlocks(retained)).map(block => [block.id, block]))
  const pending = (retained.paragraphFormats ?? []).filter(change => {
    if (!selected.has(change.id)) return true
    const block = blocks.get(change.blockId)
    if (!block) throw new RangeError('归档表格行的段落格式宿主已失效。')
    if (decision === 'reject') applyDocumentParagraphFormat(block, change.before)
    return false
  })
  if (pending.length) retained.paragraphFormats = pending
  else delete retained.paragraphFormats
  return retained
}

function decideArchivedTableChild(model: DocumentModel, table: DocumentDeletedTableRevision, id: string,
  decision: DocumentRevisionDecision): DocumentDeletedTableRevision {
  const retained = cloneModel(table)
  const format = retained.paragraphFormats?.find(change => change.id === id)
  if (format) {
    const block = findDocumentBlock({ blocks: [retained.block] }, format.blockId)
    if (!block) throw new RangeError('归档表格的段落格式宿主已失效。')
    if (decision === 'reject') applyDocumentParagraphFormat(block, format.before)
    retained.paragraphFormats = retained.paragraphFormats!.filter(change => change !== format)
    if (!retained.paragraphFormats.length) delete retained.paragraphFormats
  } else {
    const changes = retained.changes ?? []
    retained.changes = decision === 'reject'
      ? rejectSelected(isolatedArchivedTable(model, retained.block), changes, new Set([id]))
      : changes.filter(change => change.id !== id)
    if (!retained.changes.length) delete retained.changes
  }
  return retained
}

function isolatedArchivedTable(model: DocumentModel, block: DocumentBlock): DocumentModel {
  return { kind: 'document', name: model.name, page: model.page, modified: false, wordCount: 0,
    defaultStyle: model.defaultStyle, blocks: [block] }
}

function deletedTableSelection(model: DocumentModel, change: DocumentDeletedTableRevision) {
  const { blocks, at } = documentDeletedTableLocation(model, change)
  const scoped = change.host ? documentModelForStoredBlockHost(model, change.host) : model
  const after = textTargets({ ...scoped, blocks: blocks.slice(at) })[0]
  const before = !after && textTargets({ ...scoped, blocks: blocks.slice(0, at) }).at(-1)
  const point = after ?? before
  if (!point) throw new RangeError('整表修订附近缺少可定位的正文。')
  return { scoped, selection: collapsedSelection({ ...point, offset: after ? 0 : runText(runsForTarget(scoped, point)).length }) }
}

function restoreDeletedTable(model: DocumentModel, change: DocumentDeletedTableRevision, preview?: 'original' | 'markup'): void {
  const { at } = documentDeletedTableLocation(model, change)
  const scoped = change.host ? documentModelForStoredBlockHost(model, change.host) : model
  const block = cloneModel(change.block)
  if (preview) {
    const isolated = isolatedArchivedTable(scoped, block)
    const changes = change.changes ?? []
    const ids = new Set(changes.filter(item => preview === 'original' || item.kind === DocRevisionKind.Deletion).map(item => item.id))
    rejectSelected(isolated, changes, ids, preview)
    const formats = new Map(change.paragraphFormats?.map(format => [format.blockId, format]))
    for (const paragraph of documentDeletedTableParagraphs(block)) {
      const format = formats.get(paragraph.id)
      if (preview === 'original' && format) applyDocumentParagraphFormat(paragraph, format.before)
      if (preview === 'markup') paragraph.runs = paragraph.runs.map(run => ({ ...run, strike: true }))
    }
  }
  scoped.blocks.splice(at, 0, block)
  if (change.host) applyDocumentBlockHostModel(model, change.host, scoped, { stored: true })
}

function restoreDeletedTables(model: DocumentModel, changes: readonly DocumentDeletedTableRevision[], ids: ReadonlySet<string>,
  preview?: 'original' | 'markup'): DocumentDeletedTableRevision[] {
  let pending = [...changes]
  for (const change of changes) {
    if (!ids.has(change.id)) continue
    const index = pending.findIndex(candidate => candidate.id === change.id), current = pending[index]!
    restoreDeletedTable(model, current, preview)
    pending = pending.flatMap((candidate, at) => {
      if (at === index) return []
      if (!sameDocumentBlockHost(candidate.host, current.host)
        || candidate.beforeBlockId !== current.beforeBlockId || candidate.afterBlockId !== current.afterBlockId) return [candidate]
      return [at < index ? { ...candidate, beforeBlockId: current.block.id } : { ...candidate, afterBlockId: current.block.id }]
    })
  }
  return pending
}

/** Apply decisions only to an isolated transaction candidate. */
export function resolveDocumentRevisions(model: DocumentModel, decision: DocumentRevisionDecision, scope: DocumentRevisionScope,
  permission: DocumentPermissionContext): DocumentRevisionDecisionResult {
  const archived = 'id' in scope ? documentNoteRevisionArchiveOwnerForRevision(model, scope.id) : undefined
  if (archived) {
    assertDocumentReviewUnlocked(model)
    for (const owner of archived.chain) {
      const blockTargets = documentNoteDeletionPermissionTargets(model, owner)
      assertDocumentPermission(model.permissionRules ?? [], permission, 'view', blockTargets)
      assertDocumentPermission(model.permissionRules ?? [], permission, 'edit', blockTargets)
    }
    let result: DocumentRevisionDecisionResult | undefined
    const archivedMove = archived.deletion.archive.revisions.noteMoves?.find(move => 'id' in scope && move.id === scope.id)
    withRestoredDocumentNoteRevisionArchives(model, archivedMove ? [archivedMove.from.blockId] : [], () => {
      result = resolveDocumentRevisionBatch(model, decision, scope, permission)
    }, ['id' in scope ? scope.id : ''])
    if (!result?.resolved.length) throw new RangeError('归档修订未能在真实内容区处理。')
    markDocumentRevisionDecision(model)
    return result
  }
  const resolved = new Set<string>(), all = 'all' in scope && scope.all
  let work = 0
  do {
    const batch = resolveDocumentRevisionBatch(model, decision, scope, permission)
    for (const id of batch.resolved) resolved.add(id)
    work += batch.resolved.length
    if (!all || !documentPendingRevisionCount(documentRevisionState(model))) break
    if (!batch.resolved.length || work > 20_000) throw new RangeError('全部修订的归档审阅未取得有界进展。')
    // Rejection exposes the retained children's real revisions. The next
    // batch rechecks their permissions and uses the updated document topology.
  } while (true)
  if (resolved.size) markDocumentRevisionDecision(model)
  return { resolved: [...resolved] }
}

function resolveDocumentRevisionBatch(model: DocumentModel, decision: DocumentRevisionDecision, scope: DocumentRevisionScope,
  permission: DocumentPermissionContext): DocumentRevisionDecisionResult {
  assertDocumentReviewUnlocked(model)
  if (decision !== 'accept' && decision !== 'reject') throw new TypeError('修订处理方式无效。')
  assertDocumentPermission(model.permissionRules ?? [], permission, 'view')
  assertDocumentPermission(model.permissionRules ?? [], permission, 'edit')
  let state = documentRevisionState(model)
  if (decision === 'reject') assertArchivedRowPictureOwners(model, state.tableRows ?? [], state.tableDeletions)
  const targets = documentRevisionTargets(model)
  if ('all' in scope && (state.unresolved.length || documentNoteRevisionArchiveOwners(state.noteDeletions ?? [])
    .some(owner => owner.deletion.archive.revisions.unresolved.length))) throw new Error('此文档含有尚不支持处理的原生修订，无法一次处理全部修订。')
  if ('id' in scope) {
    for (const table of state.tableDeletions ?? []) {
      const child = table.changes?.find(change => change.id === scope.id) ?? table.paragraphFormats?.find(change => change.id === scope.id)
      const grid = child && documentTableGrid(tableForBlock(table.block)!)
      const index = grid ? grid.rows.findIndex((_, row) => documentArchivedTableParagraphs(documentTablePhysicalRowBlocks(grid, row))
        .some(block => block.id === child.blockId)) : table.rows.findIndex(row => documentDeletedTableRowMarkId(table, row) === scope.id)
      if (index < 0) continue
      const targets = permissionTargetsForDeletedTableRevision(model, table, index)
      assertDocumentPermission(model.permissionRules ?? [], permission, 'view', targets)
      assertDocumentPermission(model.permissionRules ?? [], permission, 'edit', targets)
      const { scoped, selection } = deletedTableSelection(model, table)
      assertDocumentTextSelectionEditable(scoped, selection)
      if (child) {
        const updated = decideArchivedTableChild(scoped, table, scope.id, decision)
        setDocumentRevisionState(model, { ...state, tableDeletions: state.tableDeletions!.map(change => change === table ? updated : change) })
        return { resolved: [scope.id] }
      }
      const result = decideDeletedTableRow(table, index, decision)
      if (result.restored) {
        const groups = state.tableDeletions!.map(change => change === table ? result.restored! : change)
        const pending = restoreDeletedTables(model, groups, new Set([table.id]))
        const tableRows = [...state.tableRows ?? [], ...result.pending ?? []]
        const formats = [...state.paragraphFormats ?? [], ...result.formats ?? []]
        setDocumentRevisionState(model, { ...state, tableDeletions: pending.length ? pending : undefined,
          tableRows: tableRows.length ? tableRows : undefined, changes: [...state.changes, ...result.changes ?? []],
          paragraphFormats: formats.length ? formats : undefined })
        refreshDocumentParagraphRevisionWordCount(model)
        return { resolved: [scope.id] }
      }
      const pending = state.tableDeletions!.flatMap(change => change !== table ? [change] : result.remaining ? [result.remaining] : [])
      setDocumentRevisionState(model, { ...state, tableDeletions: pending.length ? pending : undefined })
      return { resolved: [scope.id, ...result.deleted ?? []] }
    }
    const row = state.tableRows?.find((change): change is DocumentDeletedTableRowRevision =>
      change.kind === DocRevisionKind.Deletion && Boolean(change.children?.some(child => child.id === scope.id)
        || change.paragraphFormats?.some(format => format.id === scope.id)))
    if (row) {
      assertDocumentTableRowReviewAllowed(model, row, permission, decision)
      const { scoped, selection } = documentTableRowReviewLocation(model, row)
      assertDocumentTextSelectionEditable(scoped, selection)
      const ids = new Set([scope.id])
      const updated = row.paragraphFormats?.some(format => format.id === scope.id)
        ? decideArchivedTableRowFormats(row, ids, decision)
        : decision === 'reject' ? rejectArchivedTableRowText(scoped, row, ids)
          : { ...row, children: row.children?.filter(child => child.id !== scope.id) }
      if (!updated.children?.length) delete updated.children
      setDocumentRevisionState(model, { ...state, tableRows: state.tableRows!.map(change => change === row ? updated : change) })
      return { resolved: [scope.id] }
    }
    const owner = state.paragraphs?.find((change): change is DocumentDeletedParagraphRevision =>
      change.kind === DocRevisionKind.Deletion && Boolean(change.children?.some(child => child.id === scope.id)))
    if (owner) {
      const blockTargets = permissionTargetsForParagraphRevision(model, owner)
      assertDocumentPermission(model.permissionRules ?? [], permission, 'view', blockTargets)
      assertDocumentPermission(model.permissionRules ?? [], permission, 'edit', blockTargets)
      const selection = paragraphSelection(model, targets, owner), target = targets.get(owner.beforeBlockId)
      if (!selection) throw new RangeError('归档段落的后继段落已失效。')
      const scoped = target?.host ? documentModelForStoredBlockHost(model, target.host) : model
      assertDocumentTextSelectionEditable(scoped, selection)
      let updated: DocumentDeletedParagraphRevision
      if (decision === 'reject') updated = rejectArchivedParagraphText(scoped, owner, new Set([scope.id]))
      else {
        const { children: _previous, ...retained } = owner
        const children = owner.children!.filter(child => child.id !== scope.id)
        updated = { ...retained, ...(children.length ? { children } : {}) }
      }
      setDocumentRevisionState(model, { ...state, paragraphs: state.paragraphs!.map(change => change === owner ? updated : change) })
      return { resolved: [scope.id] }
    }
  }
  const selected = selectedDocumentRevisions(model, targets, state.changes, scope)
  const formatAnchors = selectedDocumentRevisions(model, targets, (state.paragraphFormats ?? []).map(change => paragraphFormatAnchor(model, change)), scope)
  const formatIds = new Set(formatAnchors.map(change => change.id))
  const ids = new Set(selected.map(change => change.id))
  for (const change of [...selected, ...formatAnchors]) {
    const blockTargets = permissionTargetsForBlock(model, change.blockId)
    assertDocumentPermission(model.permissionRules ?? [], permission, 'view', blockTargets)
    assertDocumentPermission(model.permissionRules ?? [], permission, 'edit', blockTargets)
    const selection = range(targets, change)
    if (!selection) throw new RangeError('修订的段落已失效。')
    const target = targets.get(change.blockId), scoped = target?.host ? documentModelForStoredBlockHost(model, target.host) : model
    assertDocumentTextSelectionEditable(scoped, selection)
  }
  const paragraphs = selectedParagraphRevisions(model, targets, state.paragraphs ?? [], scope)
  const rows = (state.tableRows ?? []).filter(change => {
    if ('all' in scope) return scope.all === true
    if ('id' in scope) return change.id === scope.id
    const { selection, host, blocks } = documentTableRowReviewLocation(model, change)
    if (!sameDocumentBlockHost(host, scope.host)) return false
    const row = selection.tableSelection, requested = scope.selection.tableSelection
    if (row && requested?.tableId === row.tableId) return requested.range.startRow <= row.range.startRow && requested.range.endRow >= row.range.endRow
    if (change.kind === DocRevisionKind.Deletion) return selectedDocumentRevisions(model, targets, [{
      id: change.id, author: change.author, kind: 'deletion', runs: [], startOffset: 0, endOffset: 0,
      blockId: selection.anchor.cellBlockId ?? selection.anchor.blockId,
    }], scope).length > 0
    const anchors: DocumentTrackedRevision[] = blocks.map(block => {
      const endOffset = runText(block.runs).length, common = { id: change.id, blockId: block.id, author: change.author, startOffset: 0, endOffset }
      return endOffset ? { ...common, kind: 'insertion' } : { ...common, kind: 'deletion', runs: [] }
    })
    return selectedDocumentRevisions(model, targets, anchors, scope).length > 0
  })
  const rowIds = new Set(rows.map(change => change.id))
  for (const change of rows) assertDocumentTableRowReviewAllowed(model, change, permission, decision)
  const deletedTables = (state.tableDeletions ?? []).filter(change => {
    if ('all' in scope) return scope.all === true
    if ('id' in scope) return change.id === scope.id
    if (!sameDocumentBlockHost(change.host, scope.host)) return false
    const { anchor } = deletedTableSelection(model, change).selection
    return selectedDocumentRevisions(model, targets, [{ id: change.id, blockId: anchor.cellBlockId ?? anchor.blockId,
      kind: 'deletion', author: change.rows[0]!.author, startOffset: anchor.offset, endOffset: anchor.offset, runs: [] }], scope).length > 0
  })
  const deletedTableIds = new Set(deletedTables.map(change => change.id))
  for (const change of deletedTables) {
    const targets = permissionTargetsForDeletedTableRevision(model, change)
    assertDocumentPermission(model.permissionRules ?? [], permission, 'view', targets)
    assertDocumentPermission(model.permissionRules ?? [], permission, 'edit', targets)
    const { scoped, selection } = deletedTableSelection(model, change)
    assertDocumentTextSelectionEditable(scoped, selection)
  }
  const tableFormats = (state.tableFormats ?? []).filter(change => {
    if ('all' in scope) return scope.all === true
    if ('id' in scope) return change.id === scope.id
    const { host } = documentTableFormatReviewLocation(model, change)
    return sameDocumentBlockHost(host, scope.host) && documentTableFormatMatchesSelection(model, change, scope.selection)
  })
  const tableFormatIds = new Set(tableFormats.map(change => change.id))
  for (const change of tableFormats) {
    const targets = permissionTargetsForTableFormatRevision(model, change)
    assertDocumentPermission(model.permissionRules ?? [], permission, 'view', targets)
    assertDocumentPermission(model.permissionRules ?? [], permission, 'edit', targets)
    const { scoped, selection } = documentTableFormatReviewLocation(model, change)
    assertDocumentTextSelectionEditable(scoped, selection)
  }
  const markerIds = new Set(selectedDocumentRevisions(model, targets, (state.bodyMarkers ?? []).map(change => documentBodyMarkerRevisionAsAnchor(model, change)), scope).map(change => change.id))
  for (const change of state.bodyMarkers ?? []) if (markerIds.has(change.id)) {
    const blockTargets = documentNotePermissionTargets(model, change.noteKind, change.noteId)
    assertDocumentPermission(model.permissionRules ?? [], permission, 'view', blockTargets)
    assertDocumentPermission(model.permissionRules ?? [], permission, 'edit', blockTargets)
    const anchor = documentBodyMarkerRevisionAsAnchor(model, change), target = targets.get(anchor.blockId), selection = range(targets, anchor)
    if (!target?.host || !selection) throw new RangeError('正文标记的注释宿主已失效。')
    assertDocumentTextSelectionEditable(documentModelForStoredBlockHost(model, target.host), selection)
  }
  const notes = selectedNoteInsertions(model, targets, state.notes ?? [], scope), noteIds = new Set(notes.map(change => change.id))
  for (const change of notes) {
    const blockTargets = documentNotePermissionTargets(model, change.noteKind, change.noteId)
    assertDocumentPermission(model.permissionRules ?? [], permission, 'view', blockTargets)
    assertDocumentPermission(model.permissionRules ?? [], permission, 'edit', blockTargets)
    const reference = documentNoteRevisionReference(model, change), anchor = reference.point!
    assertDocumentTextSelectionEditable(reference.host ? documentModelForStoredBlockHost(model, reference.host) : model,
      { anchor, focus: { ...anchor, offset: anchor.offset + reference.run.text.length } })
    if (decision === 'reject') for (const dependency of documentNoteInsertionMovementDependencies(model, change)) {
      const movementTargets = documentNoteMovementPermissionTargets(model, dependency.move)
      assertDocumentPermission(model.permissionRules ?? [], permission, 'view', movementTargets)
      assertDocumentPermission(model.permissionRules ?? [], permission, 'edit', movementTargets)
      if (dependency.incoming) {
        const source = documentNoteMoveOriginInspectionModel(model, dependency.move)
        assertDocumentTextSelectionEditable(source, range(documentRevisionTargets(source), documentNoteMoveOrigin(model, dependency.move))!)
      }
      for (const owner of dependency.archived?.chain ?? []) {
        const archiveTargets = documentNoteDeletionPermissionTargets(model, owner)
        assertDocumentPermission(model.permissionRules ?? [], permission, 'view', archiveTargets)
        assertDocumentPermission(model.permissionRules ?? [], permission, 'edit', archiveTargets)
      }
    }
  }
  const noteDeletionIds = new Set(selectedDocumentRevisions(model, targets,
    (state.noteDeletions ?? []).map(change => documentNoteDeletionAsAnchor(model, change)), scope).map(change => change.id))
  const acceptedArchivedIds = decision === 'accept' && 'all' in scope
    ? documentNoteRevisionArchiveOwners((state.noteDeletions ?? []).filter(change => noteDeletionIds.has(change.id))).flatMap(owner => {
      const saved = owner.deletion.archive.revisions
      return [saved.changes, saved.paragraphs ?? [], saved.paragraphFormats ?? [], saved.notes ?? [], saved.noteMoves ?? [], saved.bodyMarkers ?? [], saved.noteDeletions ?? []]
        .flatMap(items => items.map(change => change.id))
        .concat((saved.paragraphs ?? []).flatMap(change => change.kind === DocRevisionKind.Deletion ? change.children?.map(child => child.id) ?? [] : []))
    }) : []
  for (const change of state.noteDeletions ?? []) if (noteDeletionIds.has(change.id)) {
    const blockTargets = documentNoteDeletionPermissionTargets(model, change)
    assertDocumentPermission(model.permissionRules ?? [], permission, 'view', blockTargets)
    assertDocumentPermission(model.permissionRules ?? [], permission, 'edit', blockTargets)
    const selection = range(targets, documentNoteDeletionAsAnchor(model, change))!
    assertDocumentTextSelectionEditable(change.host ? documentModelForStoredBlockHost(model, change.host) : model, selection)
  }
  const noteMoveIds = new Set(selectedDocumentRevisions(model, targets, (state.noteMoves ?? []).flatMap(move =>
    [documentNoteMoveNavigationOrigin(model, move), documentNoteMoveDestination(model, move)]), scope).map(move => move.id))
  for (const move of state.noteMoves ?? []) if (noteMoveIds.has(move.id)) {
    const blockTargets = documentNoteMovementPermissionTargets(model, move)
    assertDocumentPermission(model.permissionRules ?? [], permission, 'view', blockTargets)
    assertDocumentPermission(model.permissionRules ?? [], permission, 'edit', blockTargets)
    const source = documentNoteMoveOriginInspectionModel(model, move)
    const destinationHost = documentNoteMovementReference(model, move).host
    const destination = destinationHost ? documentModelForStoredBlockHost(model, destinationHost) : model
    const sourceTargets = documentRevisionTargets(source)
    assertDocumentTextSelectionEditable(source, range(sourceTargets, documentNoteMoveOrigin(model, move))!)
    assertDocumentTextSelectionEditable(destination, range(targets, documentNoteMoveDestination(model, move))!)
  }
  const paragraphIds = new Set(paragraphs.map(change => change.id))
  const removedParagraphs = new Set<string>(), ownedRevisionIds: string[] = []
  for (const change of paragraphs) {
    const blockTargets = permissionTargetsForParagraphRevision(model, change)
    assertDocumentPermission(model.permissionRules ?? [], permission, 'view', blockTargets)
    assertDocumentPermission(model.permissionRules ?? [], permission, 'edit', blockTargets)
    const selection = paragraphSelection(model, targets, change)
    if (!selection) throw new RangeError('整段修订的段落已失效。')
    const target = targets.get(change.kind === DocRevisionKind.Insertion ? change.blockId : change.beforeBlockId)
    const scoped = target?.host ? documentModelForStoredBlockHost(model, target.host) : model
    if (!documentSupportsParagraphRevisions(scoped)) throw new Error('内容区含有整段修订不能安全变换的关联对象。')
    assertDocumentTextSelectionEditable(scoped, selection)
  }
  if (ids.size || formatIds.size || rowIds.size || deletedTableIds.size || tableFormatIds.size || paragraphIds.size
    || noteIds.size || noteDeletionIds.size || noteMoveIds.size || markerIds.size) {
    if (markerIds.size) {
      resolveDocumentBodyMarkerRevisions(model, markerIds, decision); state = documentRevisionState(model)
      // Restoring a symbol may split one selected text insertion into two.
      // Its UTF-16 selection does not change, so include both resulting pieces.
      ids.clear()
      for (const change of selectedDocumentRevisions(model, targets, state.changes, scope)) ids.add(change.id)
    }
    if (decision === 'reject') {
      restoreParagraphFormats(model, (state.paragraphFormats ?? []).filter(change => formatIds.has(change.id)))
      restoreDocumentTableFormats(model, tableFormats)
    }
    let changes = decision === 'accept' ? state.changes.filter(change => !ids.has(change.id)) : rejectSelected(model, state.changes, ids)
    const pending: DocumentParagraphRevision[] = []
    for (const group of documentParagraphRevisionGroups(model, state.paragraphs ?? [])) {
      if (!group.revisions.some(change => paragraphIds.has(change.id))) { pending.push(...group.revisions); continue }
      const scoped = group.host ? documentModelForStoredBlockHost(model, group.host) : model
      const projected = projectDocumentParagraphRevisions(documentParagraphRevisionLayout(group.blocks, group.revisions), paragraphIds, decision)
      documentParagraphRevisionLayout(projected.blocks, projected.revisions)
      const retained = new Set(projected.blocks.map(block => block.id))
      for (const block of group.blocks) if (!retained.has(block.id)) removedParagraphs.add(block.id)
      const projection = { ...scoped, blocks: projected.blocks,
        metadata: { ...scoped.metadata, documentRevisions: { ...state, paragraphs: projected.revisions } } }
      const blockTargets = permissionTargetsForChangedParagraphRevisions({ ...scoped,
        metadata: { ...scoped.metadata, documentRevisions: { ...state, paragraphs: group.revisions } } }, projection)
      assertDocumentPermission(model.permissionRules ?? [], permission, 'view', blockTargets)
      assertDocumentPermission(model.permissionRules ?? [], permission, 'edit', blockTargets)
      if (group.host) applyDocumentBlockHostModel(model, group.host, projection, { stored: true })
      else { model.blocks = projected.blocks; refreshDocumentParagraphRevisionWordCount(model) }
      pending.push(...projected.revisions)
    }
    const tableRows = decision === 'reject' && rowIds.size
      ? rejectDocumentTableRowRevisions(model, state.tableRows ?? [], rowIds, permission)
      : { pending: state.tableRows?.filter(change => !rowIds.has(change.id)), removedBlockIds: [] }
    for (const id of tableRows.removedBlockIds) removedParagraphs.add(id)
    if (rowIds.size && decision === 'reject') refreshDocumentParagraphRevisionWordCount(model)
    // Rejecting an inserted paragraph also removes its owned inline revisions.
    // Keeping them would leave live review/writer anchors on a deleted block.
    // Accepting the paragraph leaves those independent author decisions intact.
    changes = changes.filter(change => {
      if (!removedParagraphs.has(change.blockId)) return true
      ownedRevisionIds.push(change.id); return false
    })
    // Rejecting the parent restores the archived text and activates its
    // independent changes. Accepting the deletion discards that content.
    for (const paragraph of paragraphs) if (paragraph.kind === DocRevisionKind.Deletion && paragraph.children?.length) {
      if (decision === 'reject') changes.push(...paragraph.children)
      else for (const child of paragraph.children) ownedRevisionIds.push(child.id)
    }
    for (const row of rows) if (row.kind === DocRevisionKind.Deletion && row.children?.length) {
      if (decision === 'reject') changes.push(...row.children)
      else for (const child of row.children) ownedRevisionIds.push(child.id)
    }
    const unresolved = state.unresolved.flatMap(change => {
      if (!change.blockIds.some(id => removedParagraphs.has(id))) return [change]
      const blockIds = change.blockIds.filter(id => !removedParagraphs.has(id))
      if (blockIds.length) return [{ ...change, blockIds }]
      ownedRevisionIds.push(change.id); return []
    })
    const paragraphFormats = (state.paragraphFormats ?? []).filter(change => {
      if (formatIds.has(change.id)) return false
      if (!removedParagraphs.has(change.blockId)) return true
      ownedRevisionIds.push(change.id); return false
    })
    for (const row of rows) if (row.kind === DocRevisionKind.Deletion) {
      if (decision === 'reject') paragraphFormats.push(...row.paragraphFormats ?? [])
      else for (const format of row.paragraphFormats ?? []) ownedRevisionIds.push(format.id)
    }
    const pendingDeletedTables = decision === 'reject' ? restoreDeletedTables(model, state.tableDeletions ?? [], deletedTableIds)
      : state.tableDeletions?.filter(change => !deletedTableIds.has(change.id))
    for (const table of deletedTables) {
      if (decision === 'reject') {
        changes.push(...table.changes ?? [])
        paragraphFormats.push(...table.paragraphFormats ?? [])
      } else {
        for (const child of [...table.changes ?? [], ...table.paragraphFormats ?? []]) ownedRevisionIds.push(child.id)
      }
    }
    if (deletedTableIds.size && decision === 'reject') refreshDocumentParagraphRevisionWordCount(model)
    setDocumentRevisionState(model, { ...state, changes, unresolved, paragraphs: pending.length ? pending : undefined,
      paragraphFormats: paragraphFormats.length ? paragraphFormats : undefined,
      tableRows: tableRows.pending?.length ? tableRows.pending : undefined,
      tableDeletions: pendingDeletedTables?.length ? pendingDeletedTables : undefined,
      tableFormats: state.tableFormats?.filter(change => !tableFormatIds.has(change.id)),
      bodyMarkers: documentRevisionState(model).bodyMarkers, noteDeletions: documentRevisionState(model).noteDeletions,
      noteMoves: documentRevisionState(model).noteMoves })
    if (decision === 'accept' && noteMoveIds.size) resolveDocumentNoteMovements(model, noteMoveIds, decision)
    if (noteDeletionIds.size) resolveDocumentNoteDeletions(model, noteDeletionIds, decision)
    if (decision === 'reject' && noteMoveIds.size) resolveDocumentNoteMovements(model, noteMoveIds, decision)
    if (noteIds.size) resolveDocumentNoteInsertions(model, noteIds, decision)
  }
  return { resolved: [...ids, ...formatIds, ...tableFormatIds, ...rowIds, ...deletedTableIds, ...paragraphIds, ...noteIds, ...noteDeletionIds, ...noteMoveIds, ...markerIds, ...acceptedArchivedIds, ...ownedRevisionIds] }
}

function underlineProjectedInsertions(model: DocumentModel, changes: readonly DocumentTrackedRevision[]): void {
  const targets = documentRevisionTargets(model), byBlock = new Map<string, DocumentTrackedRevision[]>()
  const hosts = new Map<string, DocumentAuxiliaryBlockHost>()
  for (const change of changes) if (change.kind === DocRevisionKind.Insertion) {
    const group = byBlock.get(change.blockId) ?? []
    group.push(change); byBlock.set(change.blockId, group)
  }
  for (const [blockId, group] of byBlock) {
    const target = targets.get(blockId), block = target && documentRevisionTargetBlock(model, target)
    if (!block) continue
    const runs: DocumentRun[] = [], intervals = sortDocumentRevisions(group)
    let position = 0, index = 0
    for (const run of block.runs) {
      const start = position, end = start + run.text.length
      position = end
      if (start === end) { runs.push(run); continue }
      let from = start
      const originalCount = runs.length
      const piece = (to: number, underline: boolean) => {
        if (to <= from) return
        runs.push({ ...run, id: runs.length === originalCount ? run.id : documentId('run'),
          text: run.text.slice(from - start, to - start), ...(underline ? { underline: true } : {}) })
        from = to
      }
      while (index < intervals.length && intervals[index]!.startOffset < end) {
        const change = intervals[index]!
        if (change.endOffset <= from) { index++; continue }
        piece(change.startOffset, false)
        piece(Math.min(end, change.endOffset), true)
        if (change.endOffset > end) break
        index++
      }
      piece(end, false)
    }
    block.runs = runs
    if (target?.host) hosts.set(documentBlockHostId(target.host), target.host)
  }
  for (const host of hosts.values()) applyDocumentBlockHostModel(model, host, documentModelForStoredBlockHost(model, host), { stored: true })
}

/** ONLYOFFICE ReviewChanges.js display modes project text without applying a decision. */
export function createDocumentRevisionPreview(model: DocumentModel, mode: DocumentRevisionPreviewMode): DocumentModel {
  if (!['original', 'final', 'markup'].includes(mode)) throw new TypeError('修订预览方式无效。')
  let state = documentRevisionState(model)
  if (state.unresolved.length) throw new Error('此文档含有尚不支持的原生修订，无法生成完整的修订预览。')
  const detached = cloneModel(model)
  setNativeDocumentReviewProtection(detached, undefined)
  if (mode !== 'final') assertArchivedRowPictureOwners(model, state.tableRows ?? [], state.tableDeletions)
  if (mode === 'original' && state.notes?.length) {
    resolveDocumentNoteInsertions(detached, new Set(state.notes.map(change => change.id)), 'reject')
    state = documentRevisionState(detached)
  }
  if (mode === 'original' && state.noteDeletions?.length) {
    // A restored parent can contain earlier revisions, including deleted notes.
    while (state.noteDeletions?.length) {
      resolveDocumentNoteDeletions(detached, new Set(state.noteDeletions.map(change => change.id)), 'reject')
      state = documentRevisionState(detached)
    }
    if (state.notes?.length) {
      resolveDocumentNoteInsertions(detached, new Set(state.notes.map(change => change.id)), 'reject')
      state = documentRevisionState(detached)
    }
  }
  if (mode === 'original' && state.noteMoves?.length) {
    resolveDocumentNoteMovements(detached, new Set(state.noteMoves.map(move => move.id)), 'reject')
    state = documentRevisionState(detached)
  }
  if (mode === 'original' && state.bodyMarkers?.length) {
    resolveDocumentBodyMarkerRevisions(detached, new Set(state.bodyMarkers.map(change => change.id)), 'reject')
    state = documentRevisionState(detached)
  }
  if (mode === 'markup' && state.bodyMarkers?.length) { projectDocumentBodyMarkerMarkup(detached); state = documentRevisionState(detached) }
  if (mode === 'original') {
    restoreParagraphFormats(detached, state.paragraphFormats ?? [])
    restoreDocumentTableFormats(detached, state.tableFormats ?? [])
  }
  if (mode === 'original') rejectSelected(detached, state.changes, new Set(state.changes.map(change => change.id)), 'original')
  if (mode === 'markup') {
    const deleted = new Set(state.changes.filter(change => change.kind === DocRevisionKind.Deletion).map(change => change.id))
    const withDeletedText = rejectSelected(detached, state.changes, deleted, 'markup')
    underlineProjectedInsertions(detached, withDeletedText)
    for (const change of state.notes ?? []) documentNoteRevisionReference(detached, change).run.underline = true
    for (const move of state.noteMoves ?? []) documentNoteMovementReference(detached, move).run.underline = true
    state = { ...documentRevisionState(detached), changes: withDeletedText }
    setDocumentRevisionState(detached, state)
    if (state.noteDeletions?.length) projectDocumentNoteDeletionMarkup(detached)
  }
  if (state.paragraphs?.length && mode !== 'final') {
    for (const group of documentParagraphRevisionGroups(detached, state.paragraphs)) {
      const rows = documentParagraphRevisionLayout(group.blocks, group.revisions).map(row => {
        const owner = row.revision
        if (owner?.kind !== DocRevisionKind.Deletion || !owner.children?.length) return row
        const selected = new Set(owner.children.filter(child => mode === 'original' || child.kind === DocRevisionKind.Deletion).map(child => child.id))
        const projected = rejectArchivedParagraphText(detached, owner, selected, mode)
        return { block: projected.block, revision: projected }
      })
      const blocks = mode === 'original' ? projectDocumentParagraphRevisions(rows, new Set(group.revisions.map(change => change.id)), 'reject').blocks
        : rows.map(({ block, revision }) => {
          if (!revision) return block
          const mark = revision.kind === DocRevisionKind.Insertion ? { underline: true } : { strike: true }
          return { ...block, runs: block.runs.map(run => ({ ...run, ...mark })) }
        })
      if (group.host) applyDocumentBlockHostModel(detached, group.host, { ...documentModelForStoredBlockHost(detached, group.host), blocks }, { stored: true })
      else detached.blocks = blocks
    }
    refreshDocumentParagraphRevisionWordCount(detached)
  }
  if (mode === 'original' && state.tableRows?.length) {
    const previewPermission = { documentId: detached.id ?? '', userId: '' }
    const rules = detached.permissionRules
    delete detached.permissionRules
    const projected = state.tableRows.map(change => {
      if (change.kind !== DocRevisionKind.Deletion) return change
      const text = change.children?.length
        ? rejectArchivedTableRowText(detached, change, new Set(change.children.map(child => child.id)), 'original') : change
      return text.paragraphFormats?.length
        ? decideArchivedTableRowFormats(text, new Set(text.paragraphFormats.map(format => format.id)), 'reject') : text
    })
    rejectDocumentTableRowRevisions(detached, projected, new Set(projected.map(change => change.id)), previewPermission)
    detached.permissionRules = rules
    refreshDocumentParagraphRevisionWordCount(detached)
  }
  if (mode === 'markup' && state.tableRows?.length) {
    const projected = state.tableRows.map(change => change.kind === DocRevisionKind.Deletion && change.children?.length
      ? rejectArchivedTableRowText(detached, change, new Set(change.children.filter(child => child.kind === DocRevisionKind.Deletion).map(child => child.id)), 'markup') : change)
    markDocumentTableRowRevisions(detached, projected)
    refreshDocumentParagraphRevisionWordCount(detached)
  }
  if (mode !== 'final' && state.tableDeletions?.length) {
    restoreDeletedTables(detached, state.tableDeletions, new Set(state.tableDeletions.map(change => change.id)), mode)
    refreshDocumentParagraphRevisionWordCount(detached)
  }
  setDocumentRevisionState(detached, { ...state, tracking: false, changes: [], paragraphs: undefined, paragraphFormats: undefined,
    tableFormats: undefined, tableRows: undefined, tableDeletions: undefined, notes: undefined,
    noteDeletions: undefined, noteMoves: undefined, bodyMarkers: undefined })
  setNativeDocumentReviewProtection(detached, undefined)
  return detached
}
