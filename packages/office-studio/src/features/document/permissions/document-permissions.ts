import { DOCUMENT_NOTE_KINDS, DocBlockType, DocHostKind, DocNoteKind, DocRevisionKind, documentNotesByKind } from '../../../domain/document-kinds'
import { documentChartAtom } from '../charts/document-chart-atom'
import type { DocumentBlock, DocumentModel, DocumentPermissionAction, DocumentPermissionRule, DocumentPermissionScope } from '../../../domain/model'
import { equivalentModelData } from '../../../platform/commands/model-equivalence'
import type { DocumentSelection, DocumentTableViewSelection, TextTarget } from '../model/document-model'
import { documentBlockAncestry, findDocumentBlock, orderedSelection, tableForBlock, textTargets } from '../model/document-model'
import { documentBlockHostForId, documentBlockHostId, documentEditingBlockHost, documentStoredBlockHosts, type DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import { documentTableCellsInRange, documentTableGrid } from '../model/document-table-grid'
import { documentTableDescendantIds, documentTableSelectedBlockIds, resolveDocumentTableViewSelection } from '../model/document-table-selection'
import { documentTableCellBlocks } from '../model/document-table-continuations'
import { documentBlockChildContainers, isDocumentStructuredBlock, visitDocumentBlocks } from '../model/document-structural-blocks'
import { flattenDocumentBody } from '../services/document-facade'
import { documentSectionIds, resolveSectionHeaderFooter, sectionIdForBlock } from '../services/section-header-footer'
import { DOCUMENT_STORY_KEYS } from '../model/document-story'
import { sameSectionStory, sectionStoryLinkedToPrevious } from '../model/document-section-stories'
import { documentImageAtom } from '../images/document-image-atom'
import { documentShapeAtom } from '../shapes/document-shape-anchors'
import { documentWatermarkChangedTargets } from '../watermark/document-watermark-permissions'
import { getDocumentEntityPermissionObjectId, getDocumentParagraphPermissionObjectId, getDocumentSectionPermissionObjectId, parseDocumentPermissionObjectId } from './document-permission-object-id'
import { paragraphRevisionBlockId, type DocumentParagraphRevision } from '../model/document-paragraph-revisions'
import { documentArchivedTableRowBlocks, documentTableRowRevisionBlocks, documentTableRowRevisionOwner,
  type DocumentTableRowRevision } from '../model/document-table-row-revisions'
import { documentTableFormatRevisionOwner, type DocumentTableFormatRevision } from '../model/document-table-format-revisions'
import { documentDeletedTableLocation, type DocumentDeletedTableRevision } from '../model/document-deleted-tables'
import { documentRevisionState } from '../model/document-revisions'
import { documentPublicSectionId } from '../model/document-public-section-id'

export interface DocumentPermissionTarget {
  scope: Exclude<DocumentPermissionScope, 'document'>
  id: string
}

/** Segment aliases use the existing canonical block-host address. */
function addHostEntityTarget(result: Map<string, DocumentPermissionTarget>, host: DocumentAuxiliaryBlockHost | undefined, type: string, id: string): void {
  if (!host) return
  const encoded = getDocumentEntityPermissionObjectId(documentBlockHostId(host), type, id)
  result.set(`entity:${encoded}`, { scope: 'entity', id: encoded })
}

function addDrawingPermissionTarget(result: Map<string, DocumentPermissionTarget>, model: DocumentModel,
  host: DocumentAuxiliaryBlockHost | undefined, id: string): void {
  result.set(`entity:${id}`, { scope: 'entity', id })
  addHostEntityTarget(result, host, 'drawing', id)
  // A linked header/footer is displayed in a different section from the author.
  // Keep both scopes even in an isolated editor without the other stored hosts.
  if (host?.kind !== DocHostKind.Story || documentEditingBlockHost(model)?.kind !== DocHostKind.Story) return
  const source = model.metadata?.documentEditingBlockSourceHost
  if (!source || typeof source !== 'object' || Reflect.get(source, 'kind') !== 'story'
    || Reflect.get(source, 'story') !== host.story) return
  const sectionId: unknown = Reflect.get(source, 'sectionId')
  if (typeof sectionId === 'string' && sectionId !== host.sectionId) addHostEntityTarget(result, { ...host, sectionId }, 'drawing', id)
}

export function permissionTargetsForAnchoredDrawing(model: DocumentModel, id: string, paragraphId?: string,
  authorHost?: DocumentAuxiliaryBlockHost): DocumentPermissionTarget[] {
  const result = new Map<string, DocumentPermissionTarget>()
  if (paragraphId) addBlockPermissionTargets(model, paragraphId, result)
  const host = documentEditingBlockHost(model) ?? (paragraphId ? documentBlockHostForId(model, paragraphId) : undefined)
  addDrawingPermissionTarget(result, model, host, id)
  addHostEntityTarget(result, authorHost, 'drawing', id)
  return [...result.values()]
}

export interface DocumentPermissionContext {
  documentId: string
  userId: string
  /** Ordered role assignments supplied by the host for this current user and document. */
  oformRoles?: readonly string[]
  defaultAllow?: boolean
  /** A detached history/inspection view can navigate and copy, but cannot author content. */
  readOnly?: boolean
  /** Local workbench administrator identity, not authenticated server authorization. */
  permissionAdminUserId?: string
}

export function canManageDocumentPermissions(context: DocumentPermissionContext): boolean {
  return !context.readOnly && context.userId === (context.permissionAdminUserId ?? context.userId)
}

export interface DocumentPermissionDecision {
  allowed: boolean
  action: DocumentPermissionAction
  deniedBy?: DocumentPermissionRule
}

export class DocumentPermissionError extends Error {
  readonly code = 'DOCUMENT_PERMISSION_DENIED'
  readonly decision: DocumentPermissionDecision

  constructor(decision: DocumentPermissionDecision) {
    super(`Document ${decision.action} permission denied`)
    this.name = 'DocumentPermissionError'
    this.decision = decision
  }
}

/** Validates permission rules before storing them in a local document snapshot. */
export function validateDocumentPermissionRules(rules: readonly DocumentPermissionRule[]): void {
  if (!Array.isArray(rules)) throw new TypeError('Document permission rules must be an array')
  const ids = new Set<string>()
  for (const rule of rules) {
    if (!rule || typeof rule !== 'object' || typeof rule.id !== 'string' || !rule.id.trim() || ids.has(rule.id)) throw new Error('Permission rule IDs must be non-empty and unique')
    ids.add(rule.id)
    if (!['document', 'section', 'paragraph', 'entity'].includes(rule.scope) || !['view', 'edit', 'copy', 'comment', 'print', 'export'].includes(rule.action)
      || !['allow', 'deny'].includes(rule.effect)) throw new TypeError(`Permission rule ${rule.id} has an invalid scope, action or effect`)
    if (!Array.isArray(rule.userIds) || !rule.userIds.every((userId: unknown) => typeof userId === 'string' && userId.trim().length > 0)
      || rule.exceptUserIds !== undefined && (!Array.isArray(rule.exceptUserIds) || !rule.exceptUserIds.every((userId: unknown) => typeof userId === 'string' && userId.trim().length > 0))) {
      throw new Error(`Permission rule ${rule.id} contains an empty user ID`)
    }
    if (rule.scope === 'document') {
      if (rule.targetId !== undefined) throw new Error(`Document rule ${rule.id} cannot have a target ID`)
    } else if (!rule.targetId?.trim()) {
      throw new Error(`Permission rule ${rule.id} requires a target ID`)
    }
    if (rule.scope !== 'document' && rule.action !== 'view' && rule.action !== 'edit') {
      throw new Error(`Scoped permission rule ${rule.id} only supports edit or view`)
    }
  }
}

/**
 * Resolves local UI/command permission. A document-level denial always wins.
 * For scoped view/edit actions, every target must allow access and any matching deny
 * overrides matching allows at that target.
 */
export function resolveDocumentPermission(
  rules: readonly DocumentPermissionRule[],
  context: DocumentPermissionContext,
  action: DocumentPermissionAction,
  targets: readonly DocumentPermissionTarget[] = [],
): DocumentPermissionDecision {
  validateDocumentPermissionRules(rules)
  if (context.readOnly && action === 'edit') return { allowed: false, action }
  const documentRule = matchingRule(rules, context.userId, action, 'document')
  if (documentRule?.effect === 'deny') return { allowed: false, action, deniedBy: documentRule }
  if (action !== 'view' && action !== 'edit' || targets.length === 0) {
    return { allowed: documentRule?.effect === 'allow' || context.defaultAllow !== false, action }
  }
  const documentAllows = documentRule?.effect === 'allow' || context.defaultAllow !== false

  for (const target of targets) {
    const scopedRules = rules.filter(rule =>
      rule.scope === target.scope && permissionRuleMatchesTarget(rule.targetId, target.id) && rule.action === action && appliesToUser(rule, context.userId),
    )
    const denial = scopedRules.find(rule => rule.effect === 'deny')
    if (denial) return { allowed: false, action, deniedBy: denial }
    if (!scopedRules.some(rule => rule.effect === 'allow') && !documentAllows) {
      return { allowed: false, action }
    }
  }
  return { allowed: true, action }
}

export function assertDocumentPermission(
  rules: readonly DocumentPermissionRule[],
  context: DocumentPermissionContext,
  action: DocumentPermissionAction,
  targets: readonly DocumentPermissionTarget[] = [],
): void {
  const decision = resolveDocumentPermission(rules, context, action, targets)
  if (!decision.allowed) throw new DocumentPermissionError(decision)
}

export function permissionTargetsForTableView(model: DocumentModel, selection: DocumentTableViewSelection): DocumentPermissionTarget[] {
  const view = resolveDocumentTableViewSelection(model, selection), block = findDocumentBlock(model, view.tableId)!
  const ids = documentTableSelectedBlockIds(documentTableGrid(tableForBlock(block)!), view.range), result = new Map<string, DocumentPermissionTarget>()
  addBlockPermissionTargets(model, view.tableId, result)
  for (const id of ids) {
    addBlockPermissionTargets(model, id, result)
    const child = findDocumentBlock(model, id)
    if (child) addInlineDrawingPermissionTargets(model, child, 0, Number.POSITIVE_INFINITY, result)
  }
  return [...result.values()]
}

export function permissionTargetsForSelection(model: DocumentModel, selection: DocumentSelection): DocumentPermissionTarget[] {
  if (selection.tableSelection) return permissionTargetsForTableView(model, selection.tableSelection)
  const { start, end } = orderedSelection(model, selection)
  const targets = textTargets(model)
  const firstIndex = targets.findIndex(target => samePoint(target, start))
  const lastIndex = targets.findIndex(target => samePoint(target, end))
  if (firstIndex < 0 || lastIndex < firstIndex) return []
  const endIndex = lastIndex > firstIndex && end.offset === 0 ? lastIndex - 1 : lastIndex
  const result = new Map<string, DocumentPermissionTarget>()
  for (const target of targets.slice(firstIndex, endIndex + 1)) {
    addBlockPermissionTargets(model, target.cellBlockId ?? target.blockId, result)
    const block = findDocumentBlock(model, target.cellBlockId ?? target.blockId)
    if (block) addInlineDrawingPermissionTargets(model, block, samePoint(target, start) ? start.offset : 0,
      samePoint(target, end) ? end.offset : Number.POSITIVE_INFINITY, result)
  }
  return [...result.values()]
}

export function permissionTargetsForRange(model: DocumentModel, startOffset: number, endOffset: number): DocumentPermissionTarget[] {
  const start = Math.max(0, Math.min(startOffset, endOffset))
  const end = Math.max(startOffset, endOffset)
  const segments = flattenDocumentBody(model).segments
  const result = new Map<string, DocumentPermissionTarget>()
  for (const segment of segments) {
    const intersects = start === end
      ? start >= segment.startOffset && start <= segment.endOffset
      : start < segment.endOffset && end > segment.startOffset
    if (intersects) {
      addBlockPermissionTargets(model, segment.cellBlockId ?? segment.blockId, result)
      const block = findDocumentBlock(model, segment.cellBlockId ?? segment.blockId)
      if (block) addInlineDrawingPermissionTargets(model, block, Math.max(0, start - segment.startOffset), end - segment.startOffset, result)
    }
  }
  return [...result.values()]
}

/** Include only placeholders actually covered by the half-open source range.
 * Whole-block callers have already collected the owning paragraph and section. */
export function addInlineDrawingPermissionTargets(model: DocumentModel, block: DocumentBlock, start: number, end: number,
  result: Map<string, DocumentPermissionTarget>): void {
  if (end <= start) return
  let offset = 0
  for (const run of block.runs) {
    if (offset >= end) break
    const next = offset + run.text.length
    if (start < next && run.text.length) {
      const shape = documentShapeAtom(run), chart = documentChartAtom(run), image = documentImageAtom(run)
      const id = image?.imageId ?? shape?.shapeId ?? chart?.chartId
      if (image && (shape || chart) || shape && chart) throw new TypeError('文档绘图字符不能同时属于多个对象。')
      if (id) addDrawingPermissionTarget(result, model, documentEditingBlockHost(model) ?? documentBlockHostForId(model, block.id), id)
    }
    offset = next
  }
}

function addBlockPermissionTargets(model: DocumentModel, blockId: string, result: Map<string, DocumentPermissionTarget>): void {
  const host = documentEditingBlockHost(model) ?? documentBlockHostForId(model, blockId)
  const hostBlocks = host && !documentEditingBlockHost(model) ? documentStoredBlockHosts(model).find(entry => documentBlockHostId(entry.host) === documentBlockHostId(host))?.blocks : undefined
  const ancestry = blockPermissionAncestry(hostBlocks ?? model.blocks, blockId)
  const block = ancestry?.at(-1)
  if (!block) return
  const sectionId = host ? permissionSectionIdForHost(model, host) : sectionIdForBlock(model, ancestry![0]!.id)
  result.set(`section:${sectionId}`, { scope: 'section', id: sectionId })
  const publicSectionId = host && typeof model.metadata?.documentEditingPublicSectionId === 'string'
    ? model.metadata.documentEditingPublicSectionId : documentPublicSectionId(model, sectionId)
  const encodedSection = getDocumentSectionPermissionObjectId('', publicSectionId)
  result.set(`section:${encodedSection}`, { scope: 'section', id: encodedSection })
  if (host?.kind === DocHostKind.NoteDecoration) {
    const sourceIds = model.metadata?.documentEditingSectionIds
    const sections = Array.isArray(sourceIds) && sourceIds.every(id => typeof id === 'string') ? sourceIds as string[] : documentSectionIds(model)
    for (const id of sections) result.set(`section:${id}`, { scope: 'section', id })
  }
  if (host) {
    const id = documentBlockHostId(host)
    result.set(`entity:${id}`, { scope: 'entity', id })
    if (host.kind === DocHostKind.Story) {
      const area = host.story.toLowerCase().includes('header') ? 'header' : 'footer'
      result.set(`entity:${host.sectionId}:${area}`, { scope: 'entity', id: `${host.sectionId}:${area}` })
    }
  }
  for (const ancestor of ancestry!) {
    result.set(`paragraph:${ancestor.id}`, { scope: 'paragraph', id: ancestor.id })
    if (host) {
      const id = getDocumentParagraphPermissionObjectId(documentBlockHostId(host), ancestor.id)
      result.set(`paragraph:${id}`, { scope: 'paragraph', id })
    }
    if (isPermissionEntity(ancestor)) {
      result.set(`entity:${ancestor.id}`, { scope: 'entity', id: ancestor.id })
      if (ancestor.type === DocBlockType.Image) addDrawingPermissionTarget(result, model, host, ancestor.id)
      else addHostEntityTarget(result, host, ancestor.type, ancestor.id)
    }
  }
}

function permissionSectionIdForHost(model: DocumentModel, host: DocumentAuxiliaryBlockHost): string {
  if (host.kind === DocHostKind.Story) return host.sectionId
  const scoped = model.metadata?.documentEditingSectionId
  if (typeof scoped === 'string') return scoped
  if (host.kind === DocHostKind.NoteDecoration) return 'first'
  const note = documentNotesByKind(model, host.noteKind)?.[host.noteId]
  const reference = note && documentBlockAncestry(model, note.referenceBlockId)
  return sectionIdForBlock(model, reference?.[0]?.id ?? note?.referenceBlockId ?? '')
}

function allPermissionBlocks(model: DocumentModel): Map<string, DocumentBlock> {
  const result = flattenBlocks(model.blocks)
  for (const entry of documentStoredBlockHosts(model)) for (const [id, block] of flattenBlocks(entry.blocks)) result.set(id, block)
  return result
}

/** Global body operations use the same section/table/paragraph scopes as selected edits. */
export function permissionTargetsForBlock(model: DocumentModel, blockId: string): DocumentPermissionTarget[] {
  const result = new Map<string, DocumentPermissionTarget>()
  addBlockPermissionTargets(model, blockId, result)
  return [...result.values()]
}

/** Deleted paragraphs retain their original ACL identity at their live anchor. */
export function permissionTargetsForParagraphRevision(model: DocumentModel, revision: DocumentParagraphRevision): DocumentPermissionTarget[] {
  const id = paragraphRevisionBlockId(revision)
  return [{ scope: 'paragraph', id }, ...permissionTargetsForBlock(model, revision.kind === DocRevisionKind.Deletion ? revision.beforeBlockId : id)]
}

/** Metadata-only decisions and undo/redo still write the deleted owner's scope. */
export function permissionTargetsForChangedParagraphRevisions(before: DocumentModel, after: DocumentModel): DocumentPermissionTarget[] {
  const previous = new Map((documentRevisionState(before).paragraphs ?? []).map(revision => [revision.id, revision]))
  const next = new Map((documentRevisionState(after).paragraphs ?? []).map(revision => [revision.id, revision]))
  const targets = new Map<string, DocumentPermissionTarget>()
  for (const id of new Set([...previous.keys(), ...next.keys()])) {
    const left = previous.get(id), right = next.get(id)
    if (equivalentModelData(left, right)) continue
    for (const target of [...(left ? permissionTargetsForParagraphRevision(before, left) : []),
      ...(right ? permissionTargetsForParagraphRevision(after, right) : [])]) targets.set(`${target.scope}:${target.id}`, target)
  }
  return [...targets.values()]
}

export function permissionTargetsForTableRowRevision(model: DocumentModel, change: DocumentTableRowRevision): DocumentPermissionTarget[] {
  const owner = documentTableRowRevisionOwner(model, change)
  if (!owner) throw new RangeError('表格行修订的宿主已失效。')
  const row = Math.min(owner.row, owner.table.rows.length - 1)
  const grid = documentTableGrid(owner.table)
  const affected = change.kind === DocRevisionKind.Insertion ? grid.rows[row]!.flatMap(entry => entry.cell.blocks)
    : grid.anchors.filter(entry => change.mergeRestarts?.includes(entry.cell.id)
      || change.continuations?.some(source => source.ownerCellId === entry.cell.id)).flatMap(entry => documentTableCellBlocks(entry.cell))
  const targets = new Map<string, DocumentPermissionTarget>()
  addBlockPermissionTargets(model, change.tableId, targets)
  for (const id of documentTableDescendantIds([...documentTableRowRevisionBlocks(owner.block, row), ...affected])) {
    addBlockPermissionTargets(model, id, targets)
    const block = findDocumentBlock({ blocks: [owner.block] }, id)
    if (block) addInlineDrawingPermissionTargets(model, block, 0, Number.POSITIVE_INFINITY, targets)
  }
  if (change.kind === DocRevisionKind.Deletion) addArchivedTableBlockTargets(targets, owner.host, documentArchivedTableRowBlocks(change))
  return [...targets.values()]
}

function addArchivedTableBlockTargets(targets: Map<string, DocumentPermissionTarget>, host: DocumentAuxiliaryBlockHost | undefined,
  blocks: readonly DocumentBlock[]): void {
  visitDocumentBlocks(blocks, block => addArchivedTableBlockTarget(targets, host, block))
}

function addArchivedTableBlockTarget(targets: Map<string, DocumentPermissionTarget>, host: DocumentAuxiliaryBlockHost | undefined,
  block: DocumentBlock): void {
  targets.set('paragraph:' + block.id, { scope: 'paragraph', id: block.id })
  if (host) {
    const encoded = getDocumentParagraphPermissionObjectId(documentBlockHostId(host), block.id)
    targets.set('paragraph:' + encoded, { scope: 'paragraph', id: encoded })
  }
  if (isPermissionEntity(block)) {
    targets.set('entity:' + block.id, { scope: 'entity', id: block.id })
    addHostEntityTarget(targets, host, block.type === DocBlockType.Image ? 'drawing' : block.type, block.id)
  }
}

export function permissionTargetsForChangedTableRowRevisions(before: DocumentModel, after: DocumentModel): DocumentPermissionTarget[] {
  const old = new Map((documentRevisionState(before).tableRows ?? []).map(change => [change.id, change]))
  const current = new Map((documentRevisionState(after).tableRows ?? []).map(change => [change.id, change]))
  const targets = new Map<string, DocumentPermissionTarget>()
  for (const id of new Set([...old.keys(), ...current.keys()])) {
    const original = old.get(id), retained = current.get(id)
    if (equivalentModelData(original, retained)) continue
    for (const target of [...(original ? permissionTargetsForTableRowRevision(before, original) : []),
      ...(retained ? permissionTargetsForTableRowRevision(after, retained) : [])]) targets.set(`${target.scope}:${target.id}`, target)
  }
  const oldTables = new Map((documentRevisionState(before).tableDeletions ?? []).map(change => [change.id, change]))
  const currentTables = new Map((documentRevisionState(after).tableDeletions ?? []).map(change => [change.id, change]))
  for (const id of new Set([...oldTables.keys(), ...currentTables.keys()])) {
    const original = oldTables.get(id), retained = currentTables.get(id)
    if (equivalentModelData(original, retained)) continue
    for (const target of [...(original ? permissionTargetsForDeletedTableRevision(before, original) : []),
      ...(retained ? permissionTargetsForDeletedTableRevision(after, retained) : [])]) targets.set(`${target.scope}:${target.id}`, target)
  }
  return [...targets.values()]
}

export function permissionTargetsForDeletedTableRevision(model: DocumentModel, change: DocumentDeletedTableRevision, row?: number): DocumentPermissionTarget[] {
  const { blocks, at, host } = documentDeletedTableLocation(model, change)
  const neighbour = blocks[at] ?? blocks[at - 1]
  const targets = new Map<string, DocumentPermissionTarget>()
  if (neighbour) for (const target of permissionTargetsForBlock(model, neighbour.id)) {
    targets.set(`${target.scope}:${target.id}`, target)
  }
  if (row === undefined) addArchivedTableBlockTargets(targets, host, [change.block])
  else {
    addArchivedTableBlockTarget(targets, host, change.block)
    addArchivedTableBlockTargets(targets, host, documentTableRowRevisionBlocks(change.block, row))
  }
  return [...targets.values()]
}
export function permissionTargetsForTableFormatRevision(model: DocumentModel, change: DocumentTableFormatRevision): DocumentPermissionTarget[] {
  const owner = documentTableFormatRevisionOwner(model, change)
  if (!owner) throw new RangeError('表格属性修订的宿主已失效。')
  const cells = documentTableCellsInRange(owner.grid, owner.range)
  const targets = [change.tableId, ...cells.flatMap(entry => [...documentTableDescendantIds(documentTableCellBlocks(entry.cell))])]
  return targets.flatMap(id => permissionTargetsForBlock(model, id))
}

export function permissionTargetsForChangedTableFormatRevisions(before: DocumentModel, after: DocumentModel): DocumentPermissionTarget[] {
  const old = new Map((documentRevisionState(before).tableFormats ?? []).map(change => [change.id, change]))
  const current = new Map((documentRevisionState(after).tableFormats ?? []).map(change => [change.id, change]))
  const targets = new Map<string, DocumentPermissionTarget>()
  for (const id of new Set([...old.keys(), ...current.keys()])) {
    const original = old.get(id), retained = current.get(id)
    if (equivalentModelData(original, retained)) continue
    for (const target of [...(original ? permissionTargetsForTableFormatRevision(before, original) : []),
      ...(retained ? permissionTargetsForTableFormatRevision(after, retained) : [])]) targets.set(`${target.scope}:${target.id}`, target)
  }
  return [...targets.values()]
}

/** An inline image has its own entity rule and inherits its paragraph/host rules. */
export function permissionTargetsForImage(model: DocumentModel, imageId: string): DocumentPermissionTarget[] {
  const result = new Map<string, DocumentPermissionTarget>()
  for (const block of allPermissionBlocks(model).values()) {
    if (block.type === DocBlockType.Image && block.id === imageId || block.runs.some(run => documentImageAtom(run)?.imageId === imageId)) {
      addBlockPermissionTargets(model, block.id, result)
      addDrawingPermissionTarget(result, model, documentEditingBlockHost(model) ?? documentBlockHostForId(model, block.id), imageId)
    }
  }
  return [...result.values()]
}

function blockPermissionAncestry(blocks: readonly DocumentBlock[], id: string): DocumentBlock[] | undefined {
  for (const block of blocks) {
    if (block.id === id) return [block]
    for (const container of documentBlockChildContainers(block)) {
      const nested = blockPermissionAncestry(container, id)
      if (nested) return [block, ...nested]
    }
  }
  return undefined
}

export function permissionTargetsForChangedBlocks(before: DocumentModel, after: DocumentModel): DocumentPermissionTarget[] {
  const beforeBlocks = allPermissionBlocks(before)
  const afterBlocks = allPermissionBlocks(after)
  const changedIds = new Set<string>()
  for (const [id, block] of beforeBlocks) {
    if (JSON.stringify(block) !== JSON.stringify(afterBlocks.get(id))) changedIds.add(id)
  }
  for (const id of afterBlocks.keys()) if (!beforeBlocks.has(id)) changedIds.add(id)
  const result = new Map<string, DocumentPermissionTarget>()
  for (const id of changedIds) {
    addBlockPermissionTargets(before, id, result)
    addBlockPermissionTargets(after, id, result)
  }
  // Compare individual objects, not the surrounding text. Editing an adjacent
  // word must not claim unchanged drawings in that paragraph.
  const drawings = (blocks: Map<string, DocumentBlock>) => {
    const entries = new Map<string, { id: string; blockId: string; value: string }>()
    for (const block of blocks.values()) for (const run of block.runs) {
      const shape = documentShapeAtom(run), chart = documentChartAtom(run), image = documentImageAtom(run)
      const id = image?.imageId ?? shape?.shapeId ?? chart?.chartId
      if (!id) continue
      const key = `${image ? 'image' : shape ? 'shape' : 'chart'}:${id}`
      if (entries.has(key) || image && (shape || chart) || shape && chart) throw new TypeError('文档绘图字符归属冲突。')
      entries.set(key, { id, blockId: block.id, value: JSON.stringify(run) })
    }
    return entries
  }
  const previousDrawings = drawings(beforeBlocks), nextDrawings = drawings(afterBlocks)
  for (const key of new Set([...previousDrawings.keys(), ...nextDrawings.keys()])) {
    const previous = previousDrawings.get(key), next = nextDrawings.get(key)
    if (previous?.blockId === next?.blockId && previous?.value === next?.value) continue
    for (const [model, entry] of [[before, previous], [after, next]] as const) {
      if (!entry) continue
      for (const target of permissionTargetsForAnchoredDrawing(model, entry.id, entry.blockId)) {
        result.set(`${target.scope}:${target.id}`, target)
      }
    }
  }
  // Binding properties and backing XML can change without changing a paragraph's
  // displayed text. Publish/undo/redo must protect those same block scopes.
  const controls = new Map((before.contentControls ?? []).map(control => [control.id, control]))
  const nextControls = new Map((after.contentControls ?? []).map(control => [control.id, control]))
  for (const id of new Set([...controls.keys(), ...nextControls.keys()])) {
    const previous = controls.get(id), next = nextControls.get(id)
    if (JSON.stringify(previous) === JSON.stringify(next)) continue
    if (previous) addBlockPermissionTargets(before, previous.blockId, result)
    if (next) addBlockPermissionTargets(after, next.blockId, result)
  }
  const xmlStores = new Map((before.customXmlParts ?? []).filter(part => part.storeItemID).map(part => [part.storeItemID!.toLowerCase(), part]))
  const nextXmlStores = new Map((after.customXmlParts ?? []).filter(part => part.storeItemID).map(part => [part.storeItemID!.toLowerCase(), part]))
  const changedStores = new Set([...new Set([...xmlStores.keys(), ...nextXmlStores.keys()])]
    .filter(store => JSON.stringify(xmlStores.get(store)) !== JSON.stringify(nextXmlStores.get(store))))
  for (const model of [before, after]) for (const control of model.contentControls ?? []) {
    if (control.dataBinding?.storeItemID && changedStores.has(control.dataBinding.storeItemID.toLowerCase())) addBlockPermissionTargets(model, control.blockId, result)
  }
  for (const target of permissionTargetsForChangedStories(before, after)) result.set(`${target.scope}:${target.id}`, target)
  for (const noteKind of DOCUMENT_NOTE_KINDS) {
    const property = noteKind === DocNoteKind.Footnote ? 'footnotes' : 'endnotes'
    for (const id of new Set([...Object.keys(before[property] ?? {}), ...Object.keys(after[property] ?? {})])) {
      if (JSON.stringify(before[property]?.[id]) === JSON.stringify(after[property]?.[id])) continue
      const host: DocumentAuxiliaryBlockHost = { kind: 'note', noteKind, noteId: id }, entityId = documentBlockHostId(host)
      result.set(`entity:${entityId}`, { scope: 'entity', id: entityId })
      for (const model of [before, after]) {
        if (!model[property]?.[id]) continue
        const sectionId = permissionSectionIdForHost(model, host)
        result.set(`section:${sectionId}`, { scope: 'section', id: sectionId })
      }
    }
  }
  if (JSON.stringify(before.sectionSetup) !== JSON.stringify(after.sectionSetup)) result.set('section:first', { scope: 'section', id: 'first' })
  for (const target of documentWatermarkChangedTargets(before, after.watermark)) result.set(`${target.scope}:${target.id}`, target)
  return [...result.values()]
}

/** Inheritance is resolved before checking actual story changes; canonical empty overrides are not separate edits. */
export function permissionTargetsForChangedStories(before: DocumentModel, after: DocumentModel): DocumentPermissionTarget[] {
  const result = new Map<string, DocumentPermissionTarget>()
  for (const sectionId of new Set([...documentSectionIds(before), ...documentSectionIds(after)])) {
    const previous = resolveSectionHeaderFooter(before, sectionId), next = resolveSectionHeaderFooter(after, sectionId)
    const firstChanged = previous.differentFirstPage !== next.differentFirstPage, evenChanged = previous.differentOddEven !== next.differentOddEven
    for (const story of DOCUMENT_STORY_KEYS) {
      const optionsChanged = firstChanged && (story.startsWith('firstPage') || story === 'header' || story === 'footer')
        || evenChanged && (story.startsWith('evenPage') || story === 'header' || story === 'footer')
      if (sameSectionStory(previous, next, story) && sectionStoryLinkedToPrevious(previous, story) === sectionStoryLinkedToPrevious(next, story) && !optionsChanged) continue
      result.set(`section:${sectionId}`, { scope: 'section', id: sectionId })
      result.set(`entity:${sectionId}:${story}`, { scope: 'entity', id: `${sectionId}:${story}` })
      const area = story.toLowerCase().includes('header') ? 'header' : 'footer'
      result.set(`entity:${sectionId}:${area}`, { scope: 'entity', id: `${sectionId}:${area}` })
    }
  }
  return [...result.values()]
}

function flattenBlocks(blocks: readonly DocumentBlock[]): Map<string, DocumentBlock> {
  const result = new Map<string, DocumentBlock>()
  for (const block of blocks) {
    result.set(block.id, block)
    for (const container of documentBlockChildContainers(block)) {
      for (const [id, nested] of flattenBlocks(container)) result.set(id, nested)
    }
  }
  return result
}

function samePoint(target: TextTarget, point: TextTarget): boolean {
  return target.blockId === point.blockId && target.row === point.row && target.col === point.col
    && (target.cellBlockId ?? target.blockId) === (point.cellBlockId ?? point.blockId)
}

function isPermissionEntity(block: DocumentBlock): boolean {
  return isDocumentStructuredBlock(block) || block.type === DocBlockType.Table || block.type === DocBlockType.Image || block.type === DocBlockType.Divider
    || block.type === DocBlockType.PageBreak || block.type === DocBlockType.ColumnBreak || block.type === DocBlockType.SectionBreak
}

function matchingRule(
  rules: readonly DocumentPermissionRule[],
  userId: string,
  action: DocumentPermissionAction,
  scope: DocumentPermissionScope,
): DocumentPermissionRule | undefined {
  const applicable = rules.filter(rule => rule.scope === scope && rule.action === action && appliesToUser(rule, userId))
  return applicable.find(rule => rule.effect === 'deny') ?? applicable.find(rule => rule.effect === 'allow')
}

function appliesToUser(rule: DocumentPermissionRule, userId: string): boolean {
  return !rule.exceptUserIds?.includes(userId) && (rule.userIds.length === 0 || rule.userIds.includes(userId))
}

function permissionRuleMatchesTarget(ruleId: string | undefined, targetId: string): boolean {
  if (ruleId === targetId) return true
  if (!ruleId) return false
  const rule = parseDocumentPermissionObjectId(ruleId), target = parseDocumentPermissionObjectId(targetId)
  if (!rule) return false
  if (!target) return rule.kind !== 'section' && !rule.segmentId && rule.id === targetId
  return rule.kind === target.kind && rule.segmentId === target.segmentId && rule.id === target.id
    && (rule.kind !== 'entity' || target.kind === 'entity' && rule.entityType === target.entityType)
}
