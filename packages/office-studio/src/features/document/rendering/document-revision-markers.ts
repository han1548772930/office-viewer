import { DocRevisionKind } from '../../../domain/document-kinds'
import type { DocumentModel } from '../../../domain/model'
import { isDocumentTextBoundary } from '../model/document-story'
import { runText } from '../model/document-model'
import { documentRevisionState, documentRevisionTargets, documentRevisionTargetBlock } from '../model/document-revisions'
import { documentArchivedTableParagraphs, documentTableRowRevisionBlocks, documentTableRowRevisionOwner } from '../model/document-table-row-revisions'
import { permissionTargetsForBlock, permissionTargetsForParagraphRevision, permissionTargetsForTableRowRevision,
  resolveDocumentPermission, type DocumentPermissionContext } from '../permissions/document-permissions'

interface Interval { start: number; end: number }
interface ParagraphMarks { length: number; intervals: Interval[] }
export type DocumentRevisionMarkerIndex = ReadonlyMap<string, ParagraphMarks>

/** Layout chrome only. The live editable model still contains only the final text. */
export function documentRevisionMarkers(model: DocumentModel, permission: DocumentPermissionContext): DocumentRevisionMarkerIndex {
  const marks = new Map<string, ParagraphMarks>(), { changes, paragraphs, paragraphFormats, tableRows } = documentRevisionState(model)
  if (!changes.length && !paragraphs?.length && !paragraphFormats?.length && !tableRows?.length) return marks
  const targets = documentRevisionTargets(model), sources = new Map<string, string | undefined>()
  for (const change of changes) {
    const blockId = change.blockId
    if (!sources.has(blockId)) {
      const allowed = resolveDocumentPermission(model.permissionRules ?? [], permission, 'view', permissionTargetsForBlock(model, blockId)).allowed
      const target = allowed && targets.get(blockId), block = target && documentRevisionTargetBlock(model, target)
      sources.set(blockId, block ? runText(block.runs) : undefined)
    }
    const text = sources.get(blockId), start = change.startOffset, end = change.endOffset
    if (text === undefined || start > end || !isDocumentTextBoundary(text, start) || !isDocumentTextBoundary(text, end)) continue
    const row = marks.get(blockId) ?? { length: text.length, intervals: [] }
    row.intervals.push({ start, end }); marks.set(blockId, row)
  }
  for (const change of paragraphs ?? []) {
    const allowed = resolveDocumentPermission(model.permissionRules ?? [], permission, 'view', permissionTargetsForParagraphRevision(model, change)).allowed
    const blockId = change.kind === DocRevisionKind.Insertion ? change.blockId : change.beforeBlockId
    const target = allowed && targets.get(blockId), block = target && documentRevisionTargetBlock(model, target)
    if (!block) continue
    const length = runText(block.runs).length
    const row = marks.get(blockId) ?? { length, intervals: [] }
    row.intervals.push({ start: 0, end: change.kind === DocRevisionKind.Insertion ? length : 0 }); marks.set(blockId, row)
  }
  for (const change of paragraphFormats ?? []) {
    const allowed = resolveDocumentPermission(model.permissionRules ?? [], permission, 'view', permissionTargetsForBlock(model, change.blockId)).allowed
    const target = allowed && targets.get(change.blockId), block = target && documentRevisionTargetBlock(model, target)
    if (!block) continue
    const length = runText(block.runs).length
    const row = marks.get(block.id) ?? { length, intervals: [] }
    row.intervals.push({ start: 0, end: length }); marks.set(block.id, row)
  }
  for (const change of tableRows ?? []) {
    const owner = documentTableRowRevisionOwner(model, change)
    if (!owner || !resolveDocumentPermission(model.permissionRules ?? [], permission, 'view', permissionTargetsForTableRowRevision(model, change)).allowed) continue
    const atEnd = owner.row === owner.table.rows.length
    const blocks = documentArchivedTableParagraphs(documentTableRowRevisionBlocks(owner.block, Math.min(owner.row, owner.table.rows.length - 1)))
    for (const block of change.kind === DocRevisionKind.Deletion ? blocks.slice(atEnd ? -1 : 0, atEnd ? undefined : 1) : blocks) {
      const length = runText(block.runs).length, row = marks.get(block.id) ?? { length, intervals: [] }
      row.intervals.push(change.kind === DocRevisionKind.Deletion ? { start: atEnd ? length : 0, end: atEnd ? length : 0 } : { start: 0, end: length })
      marks.set(block.id, row)
    }
  }
  for (const row of marks.values()) {
    row.intervals.sort((a, b) => a.start - b.start || a.end - b.end)
    const merged: Interval[] = []
    for (const interval of row.intervals) {
      const previous = merged.at(-1)
      if (previous && interval.start <= previous.end) previous.end = Math.max(previous.end, interval.end)
      else merged.push({ ...interval })
    }
    row.intervals = merged
  }
  return marks
}

export function documentRevisionOnLine(index: DocumentRevisionMarkerIndex, blockId: string, start: number, end: number): boolean {
  const row = index.get(blockId)
  if (!row) return false
  let first = 0, limit = row.intervals.length
  while (first < limit) {
    const middle = (first + limit) >>> 1
    if (row.intervals[middle]!.end < start) first = middle + 1
    else limit = middle
  }
  for (let cursor = first; cursor < row.intervals.length; cursor++) {
    const mark = row.intervals[cursor]!
    if (mark.start === mark.end) {
      if (mark.start >= start && (mark.start < end || mark.start === end && end === row.length)) return true
    } else if (mark.end > start && mark.start < end) return true
    // Pending insertion ranges do not overlap; after the first interval
    // strictly to the right of the line, all remaining intervals are later.
    if (mark.start > end) break
  }
  return false
}
