import type { DocumentModel } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { blockAtPoint, documentId, orderedSelection, runText, type DocumentRun, type DocumentSelection } from '../model/document-model'
import { documentParagraphRevisionLayout, documentSupportsParagraphRevisions, projectDocumentParagraphRevisions,
  refreshDocumentParagraphRevisionWordCount, type DocumentParagraphRevision } from '../model/document-paragraph-revisions'
import { documentRevisionInlineText, documentRevisionState, documentRevisionTargets, markDocumentRevisionDecision, rebaseDocumentRevisionsForEdit,
  setDocumentRevisionState, sortDocumentRevisions, type DocumentTrackedRevision } from '../model/document-revisions'
import { assertDocumentReviewUnlocked, hasEnforcedNativeDocumentProtection, isDocumentReviewOnly, nativeDocumentReviewPasswordRequired,
  nativeDocumentProtectionAllows, nativeDocumentReviewProtection, setNativeDocumentReviewProtection } from '../model/document-review-protection'
import { assertDocumentPermission, permissionTargetsForBlock, permissionTargetsForChangedParagraphRevisions, permissionTargetsForParagraphRevision, type DocumentPermissionContext } from '../permissions/document-permissions'
import { replaceSelectionText } from './document-text-replacement'
import { assertDocumentTextSelectionEditable } from './document-text-formatting'

export type DocumentRevisionDecision = 'accept' | 'reject'
export type DocumentRevisionPreviewMode = 'original' | 'final' | 'markup'
export type DocumentRevisionScope = { id: string } | { selection: DocumentSelection } | { all: true }
export interface DocumentRevisionInfo {
  id: string
  kind: DocumentTrackedRevision['kind']
  scope?: 'paragraph'
  author: string
  authorId?: string
  date?: string
  text: string
  selection: DocumentSelection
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
  return target && { anchor: { ...target, offset: change.startOffset }, focus: { ...target, offset: change.endOffset } }
}

function paragraphSelection(model: DocumentModel, targets: Lookup, change: DocumentParagraphRevision): DocumentSelection | undefined {
  const target = targets.get(change.kind === 'insertion' ? change.blockId : change.beforeBlockId)
  const block = target && blockAtPoint(model, target)
  if (!block) return undefined
  const anchor = { ...target!, offset: 0 }
  return { anchor, focus: { ...anchor, offset: change.kind === 'insertion' ? runText(block.runs).length : 0 } }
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
    const selection = range(targets, change), block = selection && blockAtPoint(model, selection.anchor)
    if (!selection || !block) continue
    const text = change.kind === 'deletion' ? runText(change.runs) : runText(block.runs).slice(change.startOffset, change.endOffset)
    const { id, kind, author, authorId, date } = change
    items.push({ id, kind, author, authorId, date, text, selection, editable: nativeDocumentProtectionAllows(model, 'changeTracking') && access.edit })
  }
  for (const change of state.paragraphs ?? []) {
    const blockTargets = permissionTargetsForParagraphRevision(model, change)
    try { assertDocumentPermission(model.permissionRules ?? [], permission, 'view', blockTargets) } catch { continue }
    let editable = false
    try { assertDocumentPermission(model.permissionRules ?? [], permission, 'edit', blockTargets); editable = true } catch { /* Read-only paragraph. */ }
    const selection = paragraphSelection(model, targets, change)
    if (!selection) continue
    const block = change.kind === 'deletion' ? change.block : blockAtPoint(model, selection.anchor)
    if (!block) continue
    const { id, kind, author, authorId, date } = change
    items.push({ id, kind, scope: 'paragraph', author, authorId, date, text: runText(block.runs), selection,
      editable: nativeDocumentProtectionAllows(model, 'changeTracking') && editable })
  }
  if (state.paragraphs?.length) {
    const indices = new Map([...targets.keys()].map((id, index) => [id, index]))
    const sequence = ({ selection }: DocumentRevisionInfo) => indices.get(selection.anchor.cellBlockId ?? selection.anchor.blockId) ?? -1
    items.sort((a, b) => sequence(a) - sequence(b) || a.selection.anchor.offset - b.selection.anchor.offset
      || Number(b.scope === 'paragraph' && b.kind === 'deletion') - Number(a.scope === 'paragraph' && a.kind === 'deletion'))
  }
  return { tracking: reviewOnly || (trackingOverride ?? state.tracking), globalTracking: state.tracking, localTracking: trackingOverride ?? null,
    nativeProtection: { mode: protection?.edit, enforced: hasEnforcedNativeDocumentProtection(protection), reviewOnly,
      passwordRequired: hasEnforcedNativeDocumentProtection(protection) && nativeDocumentReviewPasswordRequired(protection) }, items, unresolved: showUnresolved ? state.unresolved.length : 0 }
}

function selectedDocumentRevisions(model: DocumentModel, targets: Lookup, changes: readonly DocumentTrackedRevision[], scope: DocumentRevisionScope): DocumentTrackedRevision[] {
  if ('all' in scope && scope.all === true) return [...changes]
  if ('id' in scope) return changes.filter(change => change.id === scope.id)
  if (!('selection' in scope)) throw new TypeError('缺少修订范围。')
  const { start, end } = orderedSelection(model, scope.selection)
  const order = new Map([...targets.keys()].map((id, index) => [id, index]))
  const first = order.get(start.cellBlockId ?? start.blockId), last = order.get(end.cellBlockId ?? end.blockId)
  if (first === undefined || last === undefined || first > last) throw new RangeError('修订选区已失效。')
  return changes.filter(change => {
    const index = order.get(change.blockId)
    if (index === undefined || first > index || last < index) return false
    const from = first === index ? start.offset : 0, to = last === index ? end.offset : Number.MAX_SAFE_INTEGER
    if (change.kind === 'deletion') return from <= change.startOffset && to >= change.startOffset
    if (from === to) return change.startOffset <= from && from < change.endOffset
    return change.startOffset < to && change.endOffset > from
  })
}

function selectedParagraphRevisions(model: DocumentModel, targets: Lookup, revisions: readonly DocumentParagraphRevision[], scope: DocumentRevisionScope): DocumentParagraphRevision[] {
  if ('all' in scope && scope.all === true) return [...revisions]
  if ('id' in scope) return revisions.filter(change => change.id === scope.id)
  if (!('selection' in scope) || !revisions.length) return []
  const order = new Map([...targets.keys()].map((id, index) => [id, index]))
  const { start, end } = orderedSelection(model, scope.selection)
  const first = order.get(start.cellBlockId ?? start.blockId), last = order.get(end.cellBlockId ?? end.blockId)
  if (first === undefined || last === undefined || first > last) throw new RangeError('修订选区已失效。')
  return revisions.filter(change => {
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
    let pending = block
    for (const id of [...block].reverse().filter(change => selected.has(change.id)).map(change => change.id)) {
      const index = pending.findIndex(change => change.id === id)
      const change = pending[index]
      if (!change) throw new Error('修订的位置已改变。')
      const selection = range(targets, change)
      if (!selection) throw new RangeError('修订的段落已失效。')
      const runs = change.kind === 'deletion' ? cloneModel(change.runs).map(run => ({ ...run, id: documentId('run'),
        text: documentRevisionInlineText(run.text), ...(projection === 'markup' ? { strike: true } : {}) })) : undefined
      const replacement = runs ? runText(runs) : ''
      replaceSelectionText(model, selection, replacement, undefined, projection ? { cacheUpdate: true } : {}, runs)
      pending = sortDocumentRevisions(rebaseDocumentRevisionsForEdit(pending, {
        beforeStart: change.startOffset, beforeEnd: change.endOffset,
        afterStart: change.startOffset, afterEnd: change.startOffset + replacement.length,
      }, index).filter(candidate => candidate.id !== id))
    }
    blocks.set(block[0]!.blockId, pending)
  }
  return [...blocks.values()].flat()
}

/** Apply decisions only to an isolated transaction candidate. */
export function resolveDocumentRevisions(model: DocumentModel, decision: DocumentRevisionDecision, scope: DocumentRevisionScope,
  permission: DocumentPermissionContext): DocumentRevisionDecisionResult {
  assertDocumentReviewUnlocked(model)
  if (decision !== 'accept' && decision !== 'reject') throw new TypeError('修订处理方式无效。')
  assertDocumentPermission(model.permissionRules ?? [], permission, 'view')
  assertDocumentPermission(model.permissionRules ?? [], permission, 'edit')
  const state = documentRevisionState(model), targets = documentRevisionTargets(model)
  if ('all' in scope && state.unresolved.length) throw new Error('此文档含有尚不支持处理的原生修订，无法一次处理全部修订。')
  const selected = selectedDocumentRevisions(model, targets, state.changes, scope)
  const ids = new Set(selected.map(change => change.id))
  for (const change of selected) {
    const blockTargets = permissionTargetsForBlock(model, change.blockId)
    assertDocumentPermission(model.permissionRules ?? [], permission, 'view', blockTargets)
    assertDocumentPermission(model.permissionRules ?? [], permission, 'edit', blockTargets)
    const selection = range(targets, change)
    if (!selection) throw new RangeError('修订的段落已失效。')
    assertDocumentTextSelectionEditable(model, selection)
  }
  const paragraphs = selectedParagraphRevisions(model, targets, state.paragraphs ?? [], scope)
  const paragraphIds = new Set(paragraphs.map(change => change.id))
  if (paragraphs.length && !documentSupportsParagraphRevisions(model)) throw new Error('正文含有整段修订不能安全变换的关联对象。')
  for (const change of paragraphs) {
    const blockTargets = permissionTargetsForParagraphRevision(model, change)
    assertDocumentPermission(model.permissionRules ?? [], permission, 'view', blockTargets)
    assertDocumentPermission(model.permissionRules ?? [], permission, 'edit', blockTargets)
    const selection = paragraphSelection(model, targets, change)
    if (!selection) throw new RangeError('整段修订的段落已失效。')
    assertDocumentTextSelectionEditable(model, selection)
  }
  if (ids.size || paragraphIds.size) {
    const changes = decision === 'accept' ? state.changes.filter(change => !ids.has(change.id)) : rejectSelected(model, state.changes, ids)
    const projected = paragraphIds.size ? projectDocumentParagraphRevisions(documentParagraphRevisionLayout(model.blocks, state.paragraphs ?? []), paragraphIds, decision) : undefined
    if (projected) {
      documentParagraphRevisionLayout(projected.blocks, projected.revisions)
      const projection = { ...model, blocks: projected.blocks,
        metadata: { ...model.metadata, documentRevisions: { ...state, paragraphs: projected.revisions } } }
      const blockTargets = permissionTargetsForChangedParagraphRevisions(model, projection)
      assertDocumentPermission(model.permissionRules ?? [], permission, 'view', blockTargets)
      assertDocumentPermission(model.permissionRules ?? [], permission, 'edit', blockTargets)
      model.blocks = projected.blocks
      refreshDocumentParagraphRevisionWordCount(model)
    }
    const pending = projected ? projected.revisions : state.paragraphs
    setDocumentRevisionState(model, { ...state, changes, paragraphs: pending?.length ? pending : undefined })
    markDocumentRevisionDecision(model)
  }
  return { resolved: [...ids, ...paragraphIds] }
}

function underlineProjectedInsertions(model: DocumentModel, changes: readonly DocumentTrackedRevision[]): void {
  const targets = documentRevisionTargets(model), byBlock = new Map<string, DocumentTrackedRevision[]>()
  for (const change of changes) if (change.kind === 'insertion') {
    const group = byBlock.get(change.blockId) ?? []
    group.push(change); byBlock.set(change.blockId, group)
  }
  for (const [blockId, group] of byBlock) {
    const target = targets.get(blockId), block = target && blockAtPoint(model, target)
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
  }
}

/** ONLYOFFICE ReviewChanges.js display modes project text without applying a decision. */
export function createDocumentRevisionPreview(model: DocumentModel, mode: DocumentRevisionPreviewMode): DocumentModel {
  if (!['original', 'final', 'markup'].includes(mode)) throw new TypeError('修订预览方式无效。')
  const state = documentRevisionState(model)
  if (state.unresolved.length) throw new Error('此文档含有尚不支持的原生修订，无法生成完整的修订预览。')
  const detached = cloneModel(model)
  if (mode === 'original') rejectSelected(detached, state.changes, new Set(state.changes.map(change => change.id)), 'original')
  if (mode === 'markup') {
    const deleted = new Set(state.changes.filter(change => change.kind === 'deletion').map(change => change.id))
    const withDeletedText = rejectSelected(detached, state.changes, deleted, 'markup')
    underlineProjectedInsertions(detached, withDeletedText)
  }
  if (state.paragraphs?.length && mode !== 'final') {
    const rows = documentParagraphRevisionLayout(detached.blocks, documentRevisionState(detached).paragraphs ?? [])
    if (mode === 'original') {
      detached.blocks = projectDocumentParagraphRevisions(rows, new Set(state.paragraphs.map(change => change.id)), 'reject').blocks
    } else detached.blocks = rows.map(({ block, revision }) => {
      if (!revision) return block
      const mark = revision.kind === 'insertion' ? { underline: true } : { strike: true }
      return { ...block, runs: block.runs.map(run => ({ ...run, ...mark })) }
    })
    refreshDocumentParagraphRevisionWordCount(detached)
  }
  setDocumentRevisionState(detached, { ...state, tracking: false, changes: [], paragraphs: undefined })
  setNativeDocumentReviewProtection(detached, undefined)
  return detached
}
