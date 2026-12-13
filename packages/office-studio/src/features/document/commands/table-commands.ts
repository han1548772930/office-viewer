import type { DocumentNoteTableEditResult } from '../model/document-input-session'
export type { DocumentNoteTableEditResult } from '../model/document-input-session'
import type { DocumentModel } from '../../../domain/model'
import { findDocumentBlock, tableForBlock, type DocumentSelection, type DocumentTableViewSelection } from '../model/document-model'
import {
  assertDocumentTableRange, documentTableMergeState, documentTableGrid, documentTableWholeRange, expandDocumentTableRange,
  type DocumentTableCellRange,
} from '../model/document-table-grid'
import { documentTableViewRange } from '../model/document-table-selection'
import { type DocumentPermissionContext } from '../permissions/document-permissions'
import { assertDocumentTableMutation, noteTableInsertCount, prepareDocumentNoteTableEdit, prepareDocumentNoteTableMutation, prepareDocumentNoteTableStructure, resolveDocumentNoteTableCommandTarget, prepareDocumentTableMutation, type DocumentTableMutationTarget } from './table-mutations'
import { isDocumentNoteTableCommand, type DocumentNoteTableCommand, type DocumentTableCommand } from './table-command-types'
import { documentNeedsRevisionBoundaryJournal, noteDocumentRevisionTableFormat, noteDocumentRevisionTableRowEdit } from '../model/document-revisions'
import { documentTableContinuationEntries } from '../model/document-table-continuations'

export type { DocumentTableCommand } from './table-command-types'

export interface DocumentTableSelection extends DocumentTableCellRange {
  blockId: string
  rowCount: number
  columnCount: number
  hasMergedCells: boolean
  canMergeCells: boolean
  canUnmergeCells: boolean
}

/** TextTarget.col addresses storage; this context always reports logical columns. */
export function documentTableSelection(model: DocumentModel, selection: DocumentSelection): DocumentTableSelection | undefined {
  const { anchor, focus } = selection
  if (!selection.tableSelection && (anchor.blockId !== focus.blockId || anchor.row == null || focus.row == null || anchor.col == null || focus.col == null)) return undefined
  const block = findDocumentBlock(model, selection.tableSelection?.tableId ?? focus.blockId), table = block && tableForBlock(block)
  if (!table?.rows.length) return undefined
  try {
    const grid = documentTableGrid(table), first = anchor.row === undefined || anchor.col === undefined ? undefined : grid.storedCell(anchor.row, anchor.col)
    const last = focus.row === undefined || focus.col === undefined ? undefined : grid.storedCell(focus.row, focus.col)
    if (!selection.tableSelection && (!first || !last)) return undefined
    const range = selection.tableSelection ? documentTableViewRange(grid, selection.tableSelection) : expandDocumentTableRange(grid, {
      startRow: Math.min(first!.row, last!.row), endRow: Math.max(first!.row + first!.rowSpan - 1, last!.row + last!.rowSpan - 1),
      startColumn: Math.min(first!.column, last!.column), endColumn: Math.max(first!.column + first!.colSpan - 1, last!.column + last!.colSpan - 1),
    })
    const { canMergeCells, canUnmergeCells } = documentTableMergeState(grid, range)
    return { blockId: block!.id, ...range, rowCount: grid.rowCount, columnCount: grid.columnCount,
      hasMergedCells: grid.anchors.some(owner => owner.rowSpan > 1 || owner.colSpan > 1),
      canMergeCells, canUnmergeCells }
  } catch { return undefined }
}

export function resolveDocumentTableCommandTarget(model: DocumentModel, selection: DocumentSelection, command: DocumentTableCommand): DocumentTableMutationTarget {
  const selected = documentTableSelection(model, selection), blockId = command.tableId ?? selected?.blockId
  const block = blockId && findDocumentBlock(model, blockId), table = block && tableForBlock(block)
  if (!block || !table) throw new RangeError('请先将光标或选区放在同一个表格内')
  const grid = documentTableGrid(table)
  let range = command.range ?? (selected?.blockId === block.id ? {
    startRow: selected.startRow, endRow: selected.endRow, startColumn: selected.startColumn, endColumn: selected.endColumn,
  } : documentTableWholeRange(grid))
  const { anchor, focus } = selection
  if (command.id === 'doc.command.table-delete-rows' && !command.range && !selection.tableSelection
    && focus.blockId === block.id && anchor.blockId === focus.blockId && anchor.row === focus.row && anchor.col === focus.col
    && anchor.cellBlockId === focus.cellBlockId && anchor.offset === focus.offset && focus.row !== undefined && focus.col !== undefined) {
    const owner = grid.storedCell(focus.row, focus.col)
    const continuation = owner && focus.cellBlockId && documentTableContinuationEntries(owner.cell).find(entry =>
      findDocumentBlock({ blocks: entry.content.blocks }, focus.cellBlockId!) !== undefined)
    const row = focus.row + (continuation ? continuation.offset : 0)
    range = { ...range, startRow: row, endRow: row }
  }
  if (command.id === 'doc.command.table-set-cell-text') range = { startRow: command.row, endRow: command.row, startColumn: command.column, endColumn: command.column }
  assertDocumentTableRange(grid, range)
  if (command.id === 'doc.command.table-unmerge-cells') range = documentTableMergeState(grid, range).splitRange ?? range
  return { blockId: block.id, range: { ...range } }
}

export interface DocumentTableActionState { available: boolean; reason?: string }

const tableFormatCommands = new Set<DocumentTableCommand['id']>([
  'doc.command.table-set-style', 'doc.command.table-set-align', 'doc.command.table-resize-row',
  'doc.command.table-resize-column', 'doc.command.table-distribute-rows', 'doc.command.table-distribute-columns',
  'doc.command.table-set-background', 'doc.command.table-set-border', 'doc.command.table-set-border-color',
  'doc.command.table-set-border-width', 'doc.command.table-set-border-style', 'doc.command.table-set-vertical-align',
  'doc.command.table-set-cell-margin',
])

/** UI and API use the same grid and scope rules; execution also checks the complete detached result. */
export function documentTableCommandState(model: DocumentModel, selection: DocumentSelection, command: DocumentTableCommand, permissionContext?: DocumentPermissionContext): DocumentTableActionState {
  try {
    const target = resolveDocumentTableCommandTarget(model, selection, command)
    const context = permissionContext ?? { documentId: model.id ?? '', userId: 'local-user' }
    assertDocumentTableMutation(model, selection, command, target, context)
    return { available: true }
  } catch (error) { return { available: false, reason: error instanceof Error ? error.message : String(error) } }
}

/** Publish only after model, anchors and permissions are ready; history remains document-owned. */
export function executeDocumentTableCommand(model: DocumentModel, selection: DocumentSelection, command: DocumentTableCommand, permissionContext?: DocumentPermissionContext): DocumentSelection {
  const target = resolveDocumentTableCommandTarget(model, selection, command)
  const plan = prepareDocumentTableMutation(model, selection, command, target, permissionContext ?? { documentId: model.id ?? '', userId: 'local-user' })
  if (plan.changed && (command.id === 'doc.command.table-insert-row' || command.id === 'doc.command.table-delete-rows'
    || command.id === 'doc.command.table-delete' || command.id === 'doc.command.table-delete-columns')
    && documentNeedsRevisionBoundaryJournal(model)) {
    const source = findDocumentBlock(model, target.blockId), destination = findDocumentBlock(plan.model, target.blockId)
    const previous = source ? tableForBlock(source)?.rows : undefined, rows = destination ? tableForBlock(destination)?.rows : undefined
    if (previous && rows) {
      const inserting = command.id === 'doc.command.table-insert-row'
      const retained = new Set((inserting ? previous : rows).map(row => row.id))
      noteDocumentRevisionTableRowEdit(model, inserting ? 'insertion' : 'deletion', target.blockId,
        (inserting ? rows : previous).filter(row => !retained.has(row.id)).map(row => row.id))
    } else if (previous && !destination) noteDocumentRevisionTableRowEdit(model, 'deletion', target.blockId, previous.map(row => row.id))
  }
  if (plan.changed && tableFormatCommands.has(command.id) && documentNeedsRevisionBoundaryJournal(model)) noteDocumentRevisionTableFormat(model, target.blockId)
  if (plan.changed) Object.assign(model, plan.model)
  return plan.selection
}

/** The caller owns the note host permission, history and session renewal. */
export function applyDocumentNoteTableCommand(model: DocumentModel, selection: DocumentTableViewSelection,
  command: DocumentNoteTableCommand, context: DocumentPermissionContext): DocumentTableViewSelection {
  if (command.id === 'doc.command.table-insert-row' || command.id === 'doc.command.table-insert-column' || command.id === 'doc.command.table-delete') {
    throw new RangeError('该命令可能切换注释焦点，请使用 applyDocumentNoteTableEdit。')
  }
  const plan = prepareDocumentNoteTableMutation(model, selection, command, context)
  commitNoteTableStructure(model, selection, command, plan)
  return plan.tableSelection
}

function commitNoteTableStructure(model: DocumentModel, selection: DocumentTableViewSelection,
  command: DocumentNoteTableCommand, plan: { model: DocumentModel; changed: boolean }) {
  if (!plan.changed) return
  if (tableFormatCommands.has(command.id) && documentNeedsRevisionBoundaryJournal(model)) noteDocumentRevisionTableFormat(model, selection.tableId)
  Object.assign(model, plan.model)
}

/** The caller commits the detached host once and renews its authenticated input session. */
export function applyDocumentNoteTableEdit(model: DocumentModel, selection: DocumentTableViewSelection,
  command: DocumentNoteTableCommand, context: DocumentPermissionContext): DocumentNoteTableEditResult {
  if (command.id === 'doc.command.table-unmerge-cells') {
    const plan = prepareDocumentNoteTableStructure(model, selection, command, context)
    commitNoteTableStructure(model, selection, command, plan)
    return plan.result
  }
  if (command.id !== 'doc.command.table-insert-row' && command.id !== 'doc.command.table-insert-column' && command.id !== 'doc.command.table-delete') {
    return { kind: 'table', tableSelection: applyDocumentNoteTableCommand(model, selection, command, context) }
  }
  const plan = prepareDocumentNoteTableEdit(model, selection, command, context)
  Object.assign(model, plan.model)
  return plan.result
}

export function documentNoteTableCommandState(model: DocumentModel, selection: DocumentTableViewSelection,
  command: DocumentTableCommand, context: DocumentPermissionContext): DocumentTableActionState {
  if (!isDocumentNoteTableCommand(command)) return { available: false, reason: '此命令需要文字编辑位置。' }
  try {
    const { source: target } = resolveDocumentNoteTableCommandTarget(model, selection, command, context)
    assertDocumentTableMutation(model, undefined, noteTableInsertCount(command, target.range), target, context)
    return { available: true }
  } catch (error) { return { available: false, reason: error instanceof Error ? error.message : String(error) } }
}
