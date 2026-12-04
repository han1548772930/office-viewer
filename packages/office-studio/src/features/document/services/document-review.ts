import type { DocumentModel } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { blockAtPoint, documentId, orderedSelection, runText, type DocumentSelection } from '../model/document-model'
import { documentRevisionState, documentRevisionTargets, markDocumentRevisionDecision, rebaseDocumentRevisionsForEdit,
  setDocumentRevisionState, sortDocumentRevisions, type DocumentTrackedRevision } from '../model/document-revisions'
import { assertDocumentPermission, permissionTargetsForBlock, type DocumentPermissionContext } from '../permissions/document-permissions'
import { replaceSelectionText } from './document-text-replacement'
import { assertDocumentTextSelectionEditable } from './document-text-formatting'

export type DocumentRevisionDecision = 'accept' | 'reject'
export type DocumentRevisionPreviewMode = 'original' | 'final'
export type DocumentRevisionScope = { id: string } | { selection: DocumentSelection } | { all: true }
export interface DocumentRevisionInfo {
  id: string
  kind: DocumentTrackedRevision['kind']
  author: string
  authorId?: string
  date?: string
  text: string
  selection: DocumentSelection
  editable: boolean
}
export interface DocumentReviewState { tracking: boolean; items: DocumentRevisionInfo[]; unresolved: number }
export interface DocumentRevisionDecisionResult { resolved: string[] }

type Lookup = ReturnType<typeof documentRevisionTargets>
function range(targets: Lookup, change: DocumentTrackedRevision): DocumentSelection | undefined {
  const target = targets.get(change.blockId)
  return target && { anchor: { ...target, offset: change.startOffset }, focus: { ...target, offset: change.endOffset } }
}

export function setDocumentRevisionTracking(model: DocumentModel, enabled: boolean, permission: DocumentPermissionContext): void {
  if (typeof enabled !== 'boolean') throw new TypeError('修订开关必须为布尔值。')
  assertDocumentPermission(model.permissionRules ?? [], permission, 'edit')
  const state = documentRevisionState(model)
  if (enabled !== state.tracking) setDocumentRevisionState(model, { ...state, tracking: enabled })
}

export function readDocumentReview(model: DocumentModel, permission: DocumentPermissionContext, showUnresolved: boolean): DocumentReviewState {
  assertDocumentPermission(model.permissionRules ?? [], permission, 'view')
  const state = documentRevisionState(model), targets = documentRevisionTargets(model)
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
    items.push({ id, kind, author, authorId, date, text, selection, editable: access.edit })
  }
  return { tracking: state.tracking, items, unresolved: showUnresolved ? state.unresolved.length : 0 }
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

function rejectSelected(model: DocumentModel, changes: readonly DocumentTrackedRevision[], selected: ReadonlySet<string>): DocumentTrackedRevision[] {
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
      const runs = change.kind === 'deletion' ? cloneModel(change.runs).map(run => ({ ...run, id: documentId('run') })) : undefined
      const replacement = runs ? runText(runs) : ''
      replaceSelectionText(model, selection, replacement, undefined, {}, runs)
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
  if (ids.size) {
    const changes = decision === 'accept' ? state.changes.filter(change => !ids.has(change.id)) : rejectSelected(model, state.changes, ids)
    setDocumentRevisionState(model, { ...state, changes })
    markDocumentRevisionDecision(model)
  }
  return { resolved: [...ids] }
}

export function createDocumentRevisionPreview(model: DocumentModel, mode: DocumentRevisionPreviewMode): DocumentModel {
  if (mode !== 'original' && mode !== 'final') throw new TypeError('修订预览方式无效。')
  const state = documentRevisionState(model)
  if (state.unresolved.length) throw new Error('此文档含有尚不支持的原生修订，无法生成完整的修订预览。')
  const detached = cloneModel(model)
  if (mode === 'original') rejectSelected(detached, state.changes, new Set(state.changes.map(change => change.id)))
  setDocumentRevisionState(detached, { ...state, tracking: false, changes: [] })
  return detached
}
