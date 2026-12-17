import { DocBlockType, DocColumnType, DocDrawingKind } from '../../../domain/document-kinds'
import type { DocumentNoteTableEditResult } from '../model/document-input-session'
import { documentNoteImageTarget } from '../services/document-note-image-target'
import { isDocumentReviewOnly } from '../model/document-review-protection'
import { isDocumentNoteTableCommand, type DocumentNoteTableCommand } from './table-command-types'
import { documentTracksWholeParagraphEdits, documentRevisionState } from '../model/document-revisions'
import { documentNoteBodyMarkerCollection } from '../model/document-note-body-marker'
import { reconcileDocumentDrawingOwners } from '../shapes/document-drawing-state'
import { restoreNativeDocumentTableCell } from '../model/document-table-native-cell'
import type { DocumentBlock, DocumentModel } from '../../../domain/model'
import { documentUsesModernFlavor } from '../model/document-paragraph-pagination'
import { cloneModel } from '../../../domain/serialization'
import { readOfficeEmbeddedDocBlock } from '../../../domain/office-embedded-anchor'
import { clearDocumentEmbeddedCarrier, reconcileDocumentEmbeddedEdits } from '../services/document-embedded-edits'
import {
  clampPoint, collapsedSelection, createParagraph, createRun, documentBlockAncestry, documentId,
  findDocumentBlock, findDocumentBlockContainer, runText, sliceRuns, tableForBlock, textTargets,
  type DocumentCell, type DocumentSelection, type DocumentTableViewSelection, type DocumentTable, type DocumentTableBorder, type DocumentTableBorderSide,
  type DocumentTableRow, type DocumentRun,
} from '../model/document-model'
import {
  assertDocumentTableRange, documentTableCellsInRange, documentTableGrid, documentTableWholeRange, expandDocumentTableRange,
  documentTableCellTarget, documentTableMergeState, type DocumentTableCellRange, type DocumentTableGrid, type DocumentTableGridCell,
} from '../model/document-table-grid'
import {
  assertDocumentTableBorder, assertDocumentTableColor, assertDocumentTableColumnType, assertDocumentTableMargin, DOCUMENT_TABLE_BORDER_PRESETS,
  DOCUMENT_TABLE_BORDER_SIDES, DOCUMENT_TABLE_DEFAULT_BORDER, documentTableCheckboxChecked,
  documentTableCellBorder, documentTableCellBorders, documentTableCellFill, documentTableCellMargin, documentTableColumnWidths, documentTableHorizontalOffset, documentTableRowProperties,
  applyDocumentTableRowPropertiesPatch, assertDocumentTableRowPropertiesPatch,
  assertDocumentTableBorderPatch, assertDocumentTableMarginPatch, documentTableBorderWithPatch,
} from '../model/document-table-style'
import { documentTableProjectedColumns } from '../layout/document-table-spacing'
import { documentBlockReferenceWidth } from '../services/document-content-geometry'
import { assertDocumentTablePositioning, copyDocumentTablePositioning, moveDocumentTablePositioning } from '../model/document-table-positioning'
import { planDocumentTableFieldAnchors, reconcileDocumentTableAnchors } from '../services/document-table-anchors'
import { documentPointAtClampedBodyOffset, insertDocumentBlocksAtPoint } from '../services/document-block-insertion'
import { assertDocumentTextSelectionEditable } from '../services/document-text-formatting'
import { assertDocumentContentControlBlocksEditable, assertTextRangeEditable, transformContentControlsForBlockEdit, transformContentControlsForBodyRangeEdit, validateDocumentContentControlRanges } from '../services/content-controls'
import { documentFieldLocked, documentTextFieldParagraphs, documentTextFieldRanges, transformDocumentTextFieldsForBlockRangeEdit } from '../model/document-text-fields'
import { transformDocumentCommentAnchorsForBodyRangeEdit } from '../comments/document-comment-anchors'
import { reconcileDocumentNotesAfterStructure } from '../notes/document-notes'
import { assertDocumentPermission, permissionTargetsForTableView, resolveDocumentPermission, permissionTargetsForBlock, permissionTargetsForChangedBlocks, type DocumentPermissionContext } from '../permissions/document-permissions'
import type { DocumentTableCommand, DocumentTableStylePatch } from './table-command-types'
import { createDocumentTableViewSelection, documentTableSelectedBlockIds, documentTableSelectionAfterDeletion, rebaseDocumentTableViewSelection, resolveDocumentTableViewSelection } from '../model/document-table-selection'
import { copyDocumentBlocksForPaste } from '../services/document-block-paste'
import { applyDocumentPasteDestinationStyle, type DocumentPasteDestinationStyle } from '../services/document-clipboard'
import { takeDocumentPasteBookmarks, publishDocumentPasteBookmarks } from '../services/document-bookmark-paste'
import { validateDocumentRunPatch } from '../model/document-run-range'
import { documentTableCellBlocks, documentTableCellContentContainers, documentTableContinuationEntries, rebindDocumentTableContinuations } from '../model/document-table-continuations'
import { documentTableTextOriginCells } from '../model/document-table-text-origin'
import type { DocumentContentControlBindingOriginTextEdit } from '../services/content-control-bindings'
import { materializeDocumentTablePasteSlots, copyDocumentTableSlotWidth, documentTableSlotWidth, restoreDocumentTableSlotWidth, copyDocumentCellTextProperties, documentTableFormatSlots, documentTableAppearanceSlots, documentTableSlotAppearance, restoreDocumentTableAppearance,
  documentTableExtendMerge, documentTableMergeOrigin, documentTableMergeSlotRemoved, documentTableSplitContents } from '../model/document-table-merge-origin'
import { deleteDocumentTableColumns as deleteColumns, deleteDocumentTableRows, rebuildDocumentTableRows } from '../model/document-table-row-structure'
import { reconcileDocumentContentControlTableRows } from '../model/content-control-table-rows'
import { reconcileDocumentContentControlBlockEdits } from '../model/content-control-block-edits'
import { isDocumentStructuredBlock, isDocumentTextBlock, visitDocumentBlocks } from '../model/document-structural-blocks'

export interface DocumentTableMutationTarget { blockId: string; range: DocumentTableCellRange }
export interface DocumentTableMutationPlan { model: DocumentModel; selection: DocumentSelection; changed: boolean }
interface Placement { cell: DocumentCell; row: number; column: number; rowSpan: number; colSpan: number }

function index(value: number, size: number, label: string): number {
  if (!Number.isSafeInteger(value) || value < 0 || value >= size) throw new RangeError(`表格${label}超出范围`)
  return value
}
function count(value = 1): number {
  if (!Number.isSafeInteger(value) || value < 1) throw new RangeError('表格行列数量必须为正整数')
  return value
}
function dimension(value: number): number {
  if (!Number.isFinite(value) || value <= 0) throw new RangeError('表格尺寸必须为正 CSS px')
  return value
}
function placements(grid: DocumentTableGrid): Placement[] {
  return grid.anchors.map(owner => ({ cell: owner.cell, row: owner.row, column: owner.column, rowSpan: owner.rowSpan, colSpan: owner.colSpan }))
}
function rebuild(table: DocumentTable, cells: Placement[], rows = table.rows): void {
  rebuildDocumentTableRows(table, cells, rows)
}
function blankCell(source: DocumentCell, column: number, colSpan = 1): DocumentCell {
  const paragraph = createParagraph()
  const template = allBlocks(documentTableCellBlocks(source)).find(isDocumentTextBlock)
  if (template) paragraph.style = { ...template.style }
  const style = cloneModel(source.style)
  delete style.nativeContinuations
  delete style.nativeContinuationContent
  delete style.selectedDropdownOptionId
  const { mergeOrigin: _origin, ...templateCell } = source
  return { ...templateCell, id: documentId('cell'), columnIndex: column, rowSpan: 1, colSpan,
    style, blocks: [paragraph] }
}

export function documentTableReferenceWidth(model: DocumentModel, tableId: string): number {
  return documentBlockReferenceWidth(model, tableId)
}

export function documentTableSelectionForCell(model: DocumentModel, blockId: string, row: number, column: number, offset = 0): DocumentSelection {
  const block = findDocumentBlock(model, blockId), table = block && tableForBlock(block)
  if (!table) throw new RangeError('表格已不存在')
  const owner = documentTableGrid(table).cellAt(row, column)
  if (!owner) throw new RangeError('表格单元格已不存在')
  const descendants = new Set(allBlocks(documentTableCellBlocks(owner.cell)).map(block => block.id))
  const target = textTargets(model).find(candidate => descendants.has(candidate.cellBlockId ?? candidate.blockId))
  if (target) return collapsedSelection(clampPoint(model, { ...target, offset }))
  const paragraph = createParagraph()
  owner.cell.blocks.push(paragraph)
  return collapsedSelection({ ...documentTableCellTarget(blockId, owner, paragraph.id), offset: 0 })
}

function allBlocks(blocks: readonly DocumentBlock[]): DocumentBlock[] {
  const result: DocumentBlock[] = []
  visitDocumentBlocks(blocks, block => result.push(block))
  return result
}

/** Permissions cover unchanged paragraphs whose cell membership or geometry is changed too. */
function selectedCellsOnly(command: DocumentTableCommand): boolean {
  return ['doc.command.table-merge-cells', 'doc.command.table-unmerge-cells', 'doc.command.table-set-background',
    'doc.command.table-set-border', 'doc.command.table-set-border-color', 'doc.command.table-set-border-width', 'doc.command.table-set-border-style',
    'doc.command.table-set-vertical-align', 'doc.command.table-set-text-align', 'doc.command.table-set-cell-margin', 'doc.command.table-set-cell-text', 'doc.command.table-set-range-text'].includes(command.id)
    && !('scope' in command && command.scope === 'table')
}

/** Cell formatting visits intersecting owners once. Only structural and content edits require merge closure. */
function tableMutationCells(grid: DocumentTableGrid, range: DocumentTableCellRange, command: DocumentTableCommand) {
  if (command.id === 'doc.command.table-unmerge-cells') {
    const split = documentTableMergeState(grid, range).splitRange
    return documentTableCellsInRange(grid, split ?? range)
  }
  if (command.id === 'doc.command.table-set-cell-text') return [tableCellTextEdit(grid, command).owner]
  if (command.id === 'doc.command.table-set-range-text') {
    return tableRangeTextEdits(grid, range, command).map(edit => edit.owner)
  }
  return documentTableCellsInRange(grid, range)

}

export function documentTablePermissionTargets(model: DocumentModel, grid: DocumentTableGrid, target: DocumentTableMutationTarget, command: DocumentTableCommand) {
  const owners = selectedCellsOnly(command) ? tableMutationCells(grid, target.range, command) : grid.anchors
  const affected = new Set(owners)
  if (selectedCellsOnly(command) && ['doc.command.table-set-background', 'doc.command.table-set-cell-margin',
    'doc.command.table-set-vertical-align'].includes(command.id)) {
    const slots = documentTableFormatSlots(grid, owners, target.range, true)
    affected.clear()
    for (const owner of slots.cells) affected.add(owner)
  }
  if (['doc.command.table-set-border', 'doc.command.table-set-border-color', 'doc.command.table-set-border-width', 'doc.command.table-set-border-style'].includes(command.id)) {
    const range = target.range, slots = documentTableFormatSlots(grid, owners, range, true)
    affected.clear()
    for (const owner of slots.cells) affected.add(owner)
    for (const owner of slots.cells) for (const side of DOCUMENT_TABLE_BORDER_SIDES) {
      if (!borderSideInRange(owner, side, range)) continue
      if (command.id === 'doc.command.table-set-border' && !command.replacePreset && !borderPresetApplies(owner, side, range, command.preset)) continue
      for (const neighbour of sharedBorderNeighbours(slots, owner, side)) affected.add(neighbour)
    }
  }
  const offsetTarget = command.id === 'doc.command.table-move' && command.targetOffset !== undefined ? documentPointAtClampedBodyOffset(model, command.targetOffset) : undefined
  const contentIds = command.id === 'doc.command.table-set-text-align'
    ? documentTableSelectedBlockIds(grid, target.range)
    : new Set([...affected].flatMap(owner => allBlocks(documentTableCellBlocks(owner.cell)).map(block => block.id)))
  const ids = [target.blockId, ...contentIds,
    ...(offsetTarget ? [offsetTarget.cellBlockId ?? offsetTarget.blockId] : []),
    ...('targetBlockId' in command && command.targetBlockId ? [command.targetBlockId] : [])]
  return ids.flatMap(id => permissionTargetsForBlock(model, id))
}

function insertRows(table: DocumentTable, grid: DocumentTableGrid, at: number, amount: number, templateRow: number, title = false): void {
  const cells = placements(grid), source = table.rows[templateRow]!
  const rows = [...table.rows]
  const { cells: _cells, ...properties } = source
  rows.splice(at, 0, ...Array.from({ length: amount }, (): DocumentTableRow => ({ ...cloneModel(properties), id: documentId('row'), cells: [] })))
  for (const owner of cells) {
    if (owner.row >= at) owner.row += amount
    else if (owner.row + owner.rowSpan > at) {
      if (owner.cell.mergeOrigin) documentTableExtendMerge(owner.cell, 'row', at - owner.row, amount,
        rows.slice(at, at + amount).map(row => row.id))
      owner.rowSpan += amount
    }
  }
  for (let row = at; row < at + amount; row++) {
    for (let column = 0; column < grid.columnCount;) {
      const spanning = cells.find(owner => row >= owner.row && row < owner.row + owner.rowSpan && column >= owner.column && column < owner.column + owner.colSpan)
      if (spanning) { column = spanning.column + spanning.colSpan; continue }
      const template = grid.cellAt(templateRow, column)!
      let colSpan = title ? 1 : Math.min(template.column + template.colSpan - column, grid.columnCount - column)
      const nextSpanning = cells.filter(owner => row >= owner.row && row < owner.row + owner.rowSpan && owner.column > column).sort((a, b) => a.column - b.column)[0]
      if (nextSpanning) colSpan = Math.min(colSpan, nextSpanning.column - column)
      cells.push({ cell: blankCell(template.cell, column, colSpan), row, column, rowSpan: 1, colSpan })
      column += colSpan
    }
  }
  const header = table.headerRowCount ?? 0
  if (templateRow < header) table.headerRowCount = header + amount
  if (table.rowStyles) table.rowStyles.splice(at, 0, ...Array.from({ length: amount }, () => cloneModel(table.rowStyles![templateRow] ?? {})))
  rebuild(table, cells, rows)
}

function insertColumns(table: DocumentTable, grid: DocumentTableGrid, at: number, amount: number, templateColumn: number, modern: boolean): void {
  const cells = placements(grid)
  for (const owner of cells) {
    if (owner.column >= at) owner.column += amount
    else if (owner.column + owner.colSpan > at) {
      documentTableExtendMerge(owner.cell, 'column', at - owner.column, amount)
      owner.colSpan += amount
    }
  }
  for (let row = 0; row < grid.rowCount; row++) for (let column = at; column < at + amount; column++) {
    if (cells.some(owner => row >= owner.row && row < owner.row + owner.rowSpan && column >= owner.column && column < owner.column + owner.colSpan)) continue
    cells.push({ cell: blankCell(grid.cellAt(row, templateColumn)!.cell, column), row, column, rowSpan: 1, colSpan: 1 })
  }
  if (table.columnWidths?.length) {
    const total = table.columnWidths.reduce((sum, width) => sum + width, 0)
    const inserted = modern ? (table.columnWidths[at - 1] ?? 100) : table.columnWidths[templateColumn]!
    const scale = modern ? 1 : total / (total + inserted * amount)
    if (table.style) delete table.style.nativeGridTwips
    if (modern && table.style?.width !== undefined) {
      table.style.width = total + inserted * amount
      delete table.style.preferredWidth
    }
    const widths = table.columnWidths.map(width => width * scale)
    widths.splice(at, 0, ...Array.from({ length: amount }, () => inserted * scale))
    table.columnWidths = widths
  }
  if (table.columnTypes) table.columnTypes = Object.fromEntries(Object.entries(table.columnTypes).map(([column, config]) => [Number(column) >= at ? Number(column) + amount : Number(column), config]))
  rebuild(table, cells)
}

function deleteRows(table: DocumentTable, grid: DocumentTableGrid, start: number, end: number): void {
  deleteDocumentTableRows(table, grid, start, end)
}

function mergeCells(table: DocumentTable, grid: DocumentTableGrid, source: DocumentTableCellRange): void {
  if (!documentTableMergeState(grid, source).canMergeCells) throw new RangeError('合并需要至少两个未合并的单元格，选区不能包含合并格')
  const range = source, selected = documentTableCellsInRange(grid, range)
  const first = grid.cellAt(range.startRow, range.startColumn)!, lastTop = grid.cellAt(range.startRow, range.endColumn)!, lastBottom = grid.cellAt(range.endRow, range.startColumn)!
  const selectedIds = new Set(selected.map(owner => owner.cell.id))
  const content = selected.flatMap(owner => documentTableCellBlocks(owner.cell))
  for (const owner of selected) { delete owner.cell.style.nativeContinuationContent; delete owner.cell.style.nativeContinuations }
  first.cell.mergeOrigin = documentTableMergeOrigin(grid, range, selected)
  first.cell.blocks = content
  first.cell.style.borders = { top: documentTableCellBorder(grid, first, 'top'), left: documentTableCellBorder(grid, first, 'left'),
    right: documentTableCellBorder(grid, lastTop, 'right'), bottom: documentTableCellBorder(grid, lastBottom, 'bottom') }
  const merged: Placement = { cell: first.cell, row: range.startRow, column: range.startColumn,
    rowSpan: range.endRow - range.startRow + 1, colSpan: range.endColumn - range.startColumn + 1 }
  rebuild(table, [...placements(grid).filter(owner => !selectedIds.has(owner.cell.id)), merged])
}

function unmergeCells(table: DocumentTable, grid: DocumentTableGrid, range: DocumentTableCellRange): void {
  const split = documentTableMergeState(grid, range).splitRange
  if (!split) throw new RangeError('选区左上角没有合并单元格')
  if (table.titleRow && split.startRow === 0 && split.startColumn === 0) table.titleRow = false
  const selected = [grid.cellAt(split.startRow, split.startColumn)!]
  const ids = new Set(selected.map(owner => owner.cell.id)), cells = placements(grid).filter(owner => !ids.has(owner.cell.id))
  for (const owner of selected) {
    const contents = documentTableSplitContents(grid, owner), parts = owner.cell.mergeOrigin?.cells
    const appearances = documentTableAppearanceSlots(grid, owner)
    const template = { ...owner.cell, style: cloneModel(owner.cell.style) }
    delete owner.cell.mergeOrigin
    const borders = documentTableCellBorders(grid, owner)
    const continuations = new Map(documentTableContinuationEntries(owner.cell).map(entry => [entry.offset, entry.content]))
    const native = owner.cell.style.nativeContinuations as Record<string, unknown> | undefined
    const nativeSingleColumn = owner.colSpan === 1 && native && Object.values(native).some(value =>
      value && typeof value === 'object' && 'physicalBaseline' in value)
    delete owner.cell.style.nativeContinuationContent
    delete owner.cell.style.nativeContinuations
    for (let row = owner.row; row < owner.row + owner.rowSpan; row++) for (let column = owner.column; column < owner.column + owner.colSpan; column++) {
      const cell = row === owner.row && column === owner.column ? owner.cell : blankCell(template, column)
      const part = (row - owner.row) * owner.colSpan + column - owner.column
      const original = contents?.[part]
      if (original) {
        cell.id = original.id
        cell.blocks = parts?.[part]?.inserted && !original.blocks.length ? [createParagraph()] : original.blocks
      }
      if (row > owner.row && column === owner.column) {
        const continuation = continuations.get(row - owner.row)
        if (continuation) cell.blocks = continuation.blocks
        const properties = native?.[row - owner.row]
        if (properties && typeof properties === 'object' && !Array.isArray(properties)) {
          restoreNativeDocumentTableCell(table, cell, properties as Record<string, unknown>)
        }
      }
      if (parts) {
        const selected = original && parts[part]?.selectedDropdownOptionId, config = table.columnTypes?.[column]
        if (selected !== undefined && config?.type === DocColumnType.Dropdown
          && config.dropdownOptions?.some(option => option.id === selected && option.label === cellText(cell))) {
          cell.style.selectedDropdownOptionId = selected
        } else delete cell.style.selectedDropdownOptionId
      }
      const width = appearances?.[part]?.width
      if (width) restoreDocumentTableSlotWidth(cell, width, table.columnWidths?.[column])
      const appearance = appearances?.[part]?.appearance
      if (appearance) restoreDocumentTableAppearance(cell, appearance)
      else if (!nativeSingleColumn) cell.style = { ...cell.style, borders: {
        top: row === owner.row ? borders.top : { ...DOCUMENT_TABLE_DEFAULT_BORDER },
        bottom: row === owner.row + owner.rowSpan - 1 ? borders.bottom : { ...DOCUMENT_TABLE_DEFAULT_BORDER },
        left: column === owner.column ? borders.left : { ...DOCUMENT_TABLE_DEFAULT_BORDER },
        right: column === owner.column + owner.colSpan - 1 ? borders.right : { ...DOCUMENT_TABLE_DEFAULT_BORDER },
      } }
      cells.push({ cell, row, column, rowSpan: 1, colSpan: 1 })
    }
  }
  rebuild(table, cells)
}

function assertAxisBoundary(grid: DocumentTableGrid, boundary: number, axis: 'row' | 'column'): void {
  if (grid.anchors.some(owner => owner[axis] < boundary && owner[axis] + (axis === 'row' ? owner.rowSpan : owner.colSpan) > boundary)) {
    throw new RangeError('移动边界不能切开合并单元格')
  }
}

function moveAxis(table: DocumentTable, grid: DocumentTableGrid, axis: 'row' | 'column', from: number, amount: number, to: number, position: 'before' | 'after'): ReadonlyMap<number, number> | undefined {
  const size = axis === 'row' ? grid.rowCount : grid.columnCount
  index(from, size, axis === 'row' ? '起始行' : '起始列'); index(to, size, axis === 'row' ? '目标行' : '目标列')
  if (from + amount > size) throw new RangeError('移动的表格行列数量超出范围')
  if (to >= from && to < from + amount) return
  const boundary = to + (position === 'after' ? 1 : 0)
  for (const edge of [from, from + amount, boundary]) assertAxisBoundary(grid, edge, axis)
  const order = Array.from({ length: size }, (_, value) => value), moving = order.splice(from, amount)
  order.splice(boundary > from ? boundary - amount : boundary, 0, ...moving)
  const mapped = new Map(order.map((oldIndex, newIndex) => [oldIndex, newIndex]))
  const cells = placements(grid).map(owner => ({ ...owner, [axis]: mapped.get(owner[axis])! }))
  if (axis === 'row') {
    if (table.rowStyles) table.rowStyles = order.map(oldIndex => table.rowStyles![oldIndex] ?? {})
    if (table.titleRow && order[0] !== 0) table.titleRow = false
    rebuild(table, cells, order.map(oldIndex => table.rows[oldIndex]!))
  } else {
    if (table.style?.nativeGridTwips) table.style.nativeGridTwips = order.map(oldIndex => table.style!.nativeGridTwips![oldIndex] ?? null)
    if (table.columnWidths?.length) table.columnWidths = order.map(oldIndex => table.columnWidths![oldIndex]!)
    if (table.columnTypes) table.columnTypes = Object.fromEntries(Object.entries(table.columnTypes).map(([oldIndex, config]) => [mapped.get(Number(oldIndex))!, config]))
    rebuild(table, cells)
  }
  return mapped
}

function editCellAppearance(grid: DocumentTableGrid, owner: DocumentTableGridCell, range: DocumentTableCellRange,
  edit: (style: DocumentCell['style'], row: number) => void): void {
  const parts = documentTableAppearanceSlots(grid, owner)
  if (!parts) { edit(owner.cell.style, owner.row); return }
  parts.forEach((part, index) => {
    const row = owner.row + Math.floor(index / owner.colSpan), column = owner.column + index % owner.colSpan
    if (row < range.startRow || row > range.endRow || column < range.startColumn || column > range.endColumn) return
    edit(part.appearance!, row)
    if (index === 0) edit(owner.cell.style, row)
  })
}

function setCellBackground(style: Pick<DocumentCell['style'], 'fill' | 'background'>, color: string | null): void {
  delete style.background
  if (color === null) delete style.fill
  else style.fill = color
}

function sharedBorderNeighbours(grid: Pick<DocumentTableGrid, 'cellAt'>, owner: DocumentTableGridCell, side: DocumentTableBorderSide): Set<DocumentTableGridCell> {
  const horizontal = side === 'top' || side === 'bottom'
  const fixed = side === 'top' ? owner.row - 1 : side === 'bottom' ? owner.row + owner.rowSpan : side === 'left' ? owner.column - 1 : owner.column + owner.colSpan
  const adjacent = new Set<DocumentTableGridCell>()
  for (let value = horizontal ? owner.column : owner.row; value < (horizontal ? owner.column + owner.colSpan : owner.row + owner.rowSpan); value++) {
    const neighbour = horizontal ? grid.cellAt(fixed, value) : grid.cellAt(value, fixed)
    if (neighbour && neighbour !== owner) adjacent.add(neighbour)
  }
  return adjacent
}

function setSharedBorder(grid: Pick<DocumentTableGrid, 'cellAt'>, owner: DocumentTableGridCell, side: DocumentTableBorderSide, border: DocumentTableBorder): void {
  owner.cell.style.borders = { ...owner.cell.style.borders, [side]: { ...border } }
  const opposite: DocumentTableBorderSide = side === 'top' ? 'bottom' : side === 'bottom' ? 'top' : side === 'left' ? 'right' : 'left'
  for (const neighbour of sharedBorderNeighbours(grid, owner, side)) neighbour.cell.style.borders = { ...neighbour.cell.style.borders, [opposite]: { ...border } }
}

/** Do not reset a merged owner's distant edge when only its covered slots are selected. */
function borderSideInRange(owner: DocumentTableGridCell, side: DocumentTableBorderSide, range: DocumentTableCellRange): boolean {
  if (side === 'top') return owner.row >= range.startRow
  if (side === 'bottom') return owner.row + owner.rowSpan - 1 <= range.endRow
  if (side === 'left') return owner.column >= range.startColumn
  return owner.column + owner.colSpan - 1 <= range.endColumn
}

function borderPresetApplies(owner: DocumentTableGridCell, side: DocumentTableBorderSide, range: DocumentTableCellRange, preset: Extract<DocumentTableCommand, { id: 'doc.command.table-set-border' }>['preset']): boolean {
  const outer = side === 'top' ? owner.row === range.startRow : side === 'bottom' ? owner.row + owner.rowSpan - 1 === range.endRow
    : side === 'left' ? owner.column === range.startColumn : owner.column + owner.colSpan - 1 === range.endColumn
  return preset === 'all' || preset === 'none' || preset === 'outer' && outer || preset === 'inner' && !outer
    || preset === side && outer || preset === 'innerHorizontal' && !outer && (side === 'top' || side === 'bottom')
    || preset === 'innerVertical' && !outer && (side === 'left' || side === 'right')
}

function setBorders(grid: DocumentTableGrid, range: DocumentTableCellRange, command: Extract<DocumentTableCommand, { id: 'doc.command.table-set-border' }>): void {
  if (!DOCUMENT_TABLE_BORDER_PRESETS.includes(command.preset)) throw new TypeError('表格边框预设无效')
  if (command.replacePreset !== undefined && typeof command.replacePreset !== 'boolean') throw new TypeError('表格边框替换参数无效')
  if (command.borderPatch !== undefined) {
    if (command.border !== undefined) throw new TypeError('表格边框完整值与局部更改不能同时提供')
    assertDocumentTableBorderPatch(command.borderPatch)
  }
  const slots = documentTableFormatSlots(grid, documentTableCellsInRange(grid, range), range)
  const changes = slots.cells.flatMap(owner => DOCUMENT_TABLE_BORDER_SIDES.flatMap(side => {
    if (!borderSideInRange(owner, side, range)) return []
    const applies = borderPresetApplies(owner, side, range, command.preset)
    if (!applies && !command.replacePreset) return []
    const base = command.borderPatch ? documentTableCellBorder(grid, owner, side) : command.border ?? DOCUMENT_TABLE_DEFAULT_BORDER
    const border = { ...(command.borderPatch ? documentTableBorderWithPatch(base, command.borderPatch) : base),
      ...(!applies || command.preset === 'none' ? { width: 0 } : {}) }
    assertDocumentTableBorder(border)
    return [{ owner, side, border }]
  }))
  for (const { owner, side, border } of changes) setSharedBorder(slots, owner, side, border)
  slots.publish()
}

function patchBorders(grid: DocumentTableGrid, range: DocumentTableCellRange, patch: Partial<DocumentTableBorder>): void {
  assertDocumentTableBorderPatch(patch)
  const slots = documentTableFormatSlots(grid, documentTableCellsInRange(grid, range), range)
  const changes = slots.cells.flatMap(owner => DOCUMENT_TABLE_BORDER_SIDES
    .filter(side => borderSideInRange(owner, side, range)).map(side => {
    const border = documentTableBorderWithPatch(documentTableCellBorder(grid, owner, side), patch)
    assertDocumentTableBorder(border)
    return { owner, side, border }
  }))
  for (const { owner, side, border } of changes) setSharedBorder(slots, owner, side, border)
  slots.publish()
}

export function assertDocumentTableStylePatch(patch: DocumentTableStylePatch): void {
  if (!patch || typeof patch !== 'object' || Array.isArray(patch)) throw new TypeError('表格样式参数无效')
  if (patch.backgroundColor !== undefined) assertDocumentTableColor(patch.backgroundColor)
  if (patch.align !== undefined && !['left', 'center', 'right'].includes(patch.align)) throw new TypeError('整表对齐无效')
  if (patch.layout !== undefined && !['auto', 'fixed'].includes(patch.layout)) throw new TypeError('表格布局规则无效')
  for (const value of [patch.indent, patch.offsetY]) if (value !== undefined && !Number.isFinite(value)) throw new RangeError('表格位置必须为有限 CSS px')
  if (patch.positioning !== undefined && patch.positioning !== null) assertDocumentTablePositioning(patch.positioning)
  if (patch.width !== undefined) dimension(patch.width)
  if (patch.columnWidths !== undefined && (!Array.isArray(patch.columnWidths) || patch.columnWidths.length < 1 || patch.columnWidths.length > 512
    || patch.columnWidths.some(width => !Number.isFinite(width) || width <= 0))) throw new RangeError('表格列宽必须包含有效的正 CSS px')
  if (patch.cellSpacing != null && (!Number.isFinite(patch.cellSpacing) || patch.cellSpacing < 0)) throw new RangeError('表格单元格间距必须是非负有限 CSS px')
  if (patch.cellMargin !== undefined && patch.cellMargin !== null) assertDocumentTableMargin(patch.cellMargin)
  if (patch.border !== undefined) {
    if (!patch.border || typeof patch.border !== 'object' || Array.isArray(patch.border)) throw new TypeError('表格边框参数无效')
    if (patch.border.preset !== undefined && !DOCUMENT_TABLE_BORDER_PRESETS.includes(patch.border.preset)) throw new TypeError('表格边框预设无效')
    if (patch.border.patch !== undefined) {
      if ([patch.border.border, patch.border.color, patch.border.width, patch.border.style].some(value => value !== undefined)) throw new TypeError('表格边框完整值与局部更改不能同时提供')
      assertDocumentTableBorderPatch(patch.border.patch)
    }
    if (patch.border.border !== undefined) assertDocumentTableBorder(patch.border.border)
    if (patch.border.color !== undefined) assertDocumentTableColor(patch.border.color)
    assertDocumentTableBorder({ ...DOCUMENT_TABLE_DEFAULT_BORDER, ...patch.border.border,
      ...(patch.border.color !== undefined ? { color: patch.border.color ?? DOCUMENT_TABLE_DEFAULT_BORDER.color } : {}),
      ...(patch.border.width !== undefined ? { width: patch.border.width } : {}),
      ...(patch.border.style !== undefined ? { style: patch.border.style } : {}) })
  }
}

export function applyDocumentTableStylePatch(table: DocumentTable, grid: DocumentTableGrid, patch: DocumentTableStylePatch, referenceWidth: number): void {
  assertDocumentTableStylePatch(patch)
  if (patch.columnWidths && patch.columnWidths.length !== grid.columnCount) throw new RangeError('表格测量列宽与逻辑列数不一致')
  table.style ??= {}
  if (patch.cellSpacing === null) delete table.style.cellSpacing
  else if (patch.cellSpacing !== undefined) table.style.cellSpacing = patch.cellSpacing
  if (patch.backgroundColor !== undefined) {
    if (patch.backgroundColor === null) { delete table.style.fill; delete table.style.background }
    else table.style.fill = patch.backgroundColor
    const color = patch.backgroundColor, whole = documentTableWholeRange(grid)
    for (const owner of grid.anchors) editCellAppearance(grid, owner, whole, style => setCellBackground(style, color))
  }
  if (patch.border) {
    const border = { ...DOCUMENT_TABLE_DEFAULT_BORDER, ...patch.border.border,
      ...(patch.border.color !== undefined ? { color: patch.border.color ?? DOCUMENT_TABLE_DEFAULT_BORDER.color } : {}),
      ...(patch.border.width !== undefined ? { width: patch.border.width } : {}),
      ...(patch.border.style !== undefined ? { style: patch.border.style } : {}) }
    setBorders(grid, documentTableWholeRange(grid), { id: 'doc.command.table-set-border', preset: patch.border.preset ?? 'all',
      ...(patch.border.patch ? { borderPatch: patch.border.patch } : { border }) })
  }
  if (patch.columnWidths || patch.width !== undefined) {
    const base = patch.columnWidths ?? documentTableProjectedColumns(grid, referenceWidth)
    delete table.style.preferredWidth
    delete table.style.nativeGridTwips
    table.columnWidths = [...base]
  }
  if (patch.columnWidths) {
    table.style.width = patch.columnWidths.reduce((sum, width) => sum + width, 0)
  }
  if (patch.width !== undefined) {
    const widths = documentTableColumnWidths(table, grid.columnCount, referenceWidth), total = widths.reduce((sum, width) => sum + width, 0)
    table.columnWidths = widths.map(width => width * patch.width! / total)
    table.style.width = patch.width
  }
  for (const property of ['align', 'indent', 'offsetY', 'layout'] as const) if (patch[property] !== undefined) {
    Object.assign(table.style, { [property]: patch[property] })
  }
  if (patch.positioning !== undefined) {
    delete table.style.floating
    delete table.style.offsetY
    if (patch.positioning === null) delete table.style.positioning
    else table.style.positioning = copyDocumentTablePositioning(patch.positioning)
  } else if (patch.offsetY !== undefined && table.style.positioning) {
    table.style.positioning = { ...table.style.positioning,
      vertical: { anchor: table.style.positioning.vertical.anchor, offset: patch.offsetY } }
    assertDocumentTablePositioning(table.style.positioning)
  }
  if (patch.cellMargin !== undefined) {
    if (patch.cellMargin === null) delete table.style.cellMargin
    else table.style.cellMargin = { ...patch.cellMargin }
  }
}

function deleteTable(model: DocumentModel, block: DocumentBlock): DocumentSelection {
  const container = findDocumentBlockContainer(model, block.id)!, at = container.indexOf(block)
  const previousTargets = textTargets(model), ids = new Set(allBlocks([block]).map(child => child.id))
  const firstIndex = previousTargets.findIndex(target => ids.has(target.cellBlockId ?? target.blockId))
  const following = previousTargets.slice(Math.max(0, firstIndex)).find(target => !ids.has(target.cellBlockId ?? target.blockId))
  const preceding = previousTargets.slice(0, Math.max(0, firstIndex)).at(-1)
  container.splice(at, 1)
  if (!documentTextFieldParagraphs({ blocks: container }).length) container.splice(Math.min(at, container.length), 0, createParagraph())
  if (following) return collapsedSelection(clampPoint(model, { ...following, offset: 0 }))
  if (preceding) return collapsedSelection(clampPoint(model, { ...preceding, offset: Number.MAX_SAFE_INTEGER }))
  const target = textTargets(model)[0]
  return target ? collapsedSelection({ ...target, offset: 0 }) : collapsedSelection({ blockId: '', offset: 0 })
}

function isTableCellTextNoop(cell: DocumentCell, paragraphs: readonly { text: string }[], normalized: string): boolean {
  return paragraphs.length > 0 && paragraphs.map(paragraph => paragraph.text).join('\n') === normalized
    && allBlocks(documentTableCellBlocks(cell)).every(block => !readOfficeEmbeddedDocBlock(block.metadata)
      && (isDocumentTextBlock(block) || isDocumentStructuredBlock(block)))
}

function assertCellTextEditable(model: DocumentModel, owner: DocumentTableGridCell, text: string): void {
  const ids = new Set(allBlocks(documentTableCellBlocks(owner.cell)).map(block => block.id)), inputs = documentTextFieldParagraphs(model).filter(paragraph => ids.has(paragraph.block.id))
  if (isTableCellTextNoop(owner.cell, inputs, text.replace(/\r\n?/g, '\n'))) return
  assertDocumentContentControlBlocksEditable(model, ids)
  if (model.contentControls?.some(control => !control.tableRowRange && ids.has(control.blockId) && ['controlLocked', 'sdtLocked', 'contentLocked', 'sdtContentLocked'].includes(control.lock ?? ''))) throw new RangeError('单元格文本不能覆盖锁定内容控件')
  const first = inputs[0], last = inputs.at(-1)
  if (!first || !last) return
  assertTextRangeEditable(model, first.absoluteStart, last.absoluteEnd)
  if (documentTextFieldRanges(model).some(range => documentFieldLocked(range.field) && (range.absoluteStart === range.absoluteEnd
    ? range.absoluteStart >= first.absoluteStart && range.absoluteEnd <= last.absoluteEnd
    : range.absoluteStart < last.absoluteEnd && range.absoluteEnd > first.absoluteStart))) throw new RangeError('单元格文本不能覆盖锁定字段')
}

interface TableTextSlot {
  owner: DocumentTableGridCell
  index: number
  start: number
}
interface TableTextEdit {
  owner: DocumentTableGridCell
  text: string
  slot?: TableTextSlot
}

/** A direct cell command addresses the same logical slot as a one-value paste.
 * Native compact cells have no partition and retain the existing owner semantics. */
function tableCellTextEdit(grid: DocumentTableGrid,
  command: Extract<DocumentTableCommand, { id: 'doc.command.table-set-cell-text' }>): TableTextEdit {
  const { row, column, text } = command, owner = grid.cellAt(row, column)
  if (!owner || typeof text !== 'string') throw new RangeError('表格单元格或文本无效')
  if (!owner.cell.mergeOrigin) return { owner, text }
  const parts = documentTableSplitContents(grid, owner)
  if (!parts) throw new RangeError('合并格的正文边界已改变，请先拆分再编辑单格')
  const index = (row - owner.row) * owner.colSpan + column - owner.column
  const start = parts.slice(0, index).reduce((total, part) => total + part.blocks.length, 0)
  return { owner: { ...owner, cell: { ...owner.cell, blocks: parts[index]!.blocks } },
    text, slot: { owner, index, start } }
}

function setEditedOption(edit: TableTextEdit, optionId?: string): void {
  if (edit.slot) {
    const { owner, index } = edit.slot, part = owner.cell.mergeOrigin!.cells[index]!
    if (optionId === undefined) delete part.selectedDropdownOptionId
    else part.selectedDropdownOptionId = optionId
    if (index !== 0) return
  }
  if (optionId === undefined) delete edit.owner.cell.style.selectedDropdownOptionId
  else edit.owner.cell.style.selectedDropdownOptionId = optionId
}

/** Only split an intact local origin. The physical owner stays in the live model
 * while validation and field transforms see just the targeted slot's blocks. */
function tableRangeTextEdits(grid: DocumentTableGrid, range: DocumentTableCellRange,
  command: Extract<DocumentTableCommand, { id: 'doc.command.table-set-range-text' }>): TableTextEdit[] {
  if (!['clear', 'replace', 'matrix'].includes(command.mode)) throw new TypeError('表格内容操作模式无效')
  if (command.marks) validateDocumentRunPatch(command.marks)
  if (command.mode !== 'matrix') {
    if (command.mode === 'replace' && typeof command.text !== 'string') throw new TypeError('表格替换内容必须是文本')
    const edits: TableTextEdit[] = []
    let occupied: Set<string> | undefined
    const editText = () => command.mode === 'replace' && edits.length === 0 ? command.text! : ''
    for (const owner of documentTableCellsInRange(grid, range)) {
      const partial = owner.row < range.startRow || owner.column < range.startColumn
        || owner.row + owner.rowSpan - 1 > range.endRow || owner.column + owner.colSpan - 1 > range.endColumn
      if (!owner.cell.mergeOrigin) {
        if (partial) throw new RangeError('清空范围不能切开没有来源映射的合并格')
        edits.push({ owner, text: editText() })
        continue
      }
      const parts = documentTableSplitContents(grid, owner, occupied ??= new Set(grid.anchors.map(item => item.cell.id)))
      if (!parts) {
        if (partial) throw new RangeError('合并格的正文边界已改变，请先拆分再清空')
        edits.push({ owner, text: editText() })
        continue
      }
      let start = 0
      parts.forEach((part, index) => {
        const row = owner.row + Math.floor(index / owner.colSpan), column = owner.column + index % owner.colSpan
        if (row >= range.startRow && row <= range.endRow && column >= range.startColumn && column <= range.endColumn) {
          const text = editText()
          if (part.blocks.length || text) edits.push({ owner: { ...owner, cell: { ...owner.cell, blocks: part.blocks } },
            text, slot: { owner, start, index } })
        }
        start += part.blocks.length
      })
    }
    return edits
  }
  if (!Array.isArray(command.values) || !command.values.length || command.values.some(row => !Array.isArray(row) || !row.length || row.some(value => typeof value !== 'string'))) throw new TypeError('表格粘贴数据必须是文本矩阵')
  const columns = command.values.reduce((maximum, row) => Math.max(maximum, row.length), 0)
  if (command.values.length * columns > 250_000) throw new RangeError('表格单次粘贴超出单元格内存预算')
  if (range.startRow + command.values.length - 1 > range.endRow || range.startColumn + columns - 1 > range.endColumn) throw new RangeError('表格粘贴数据超出目标范围')
  const edited: TableTextEdit[] = []
  let occupied: Set<string> | undefined
  const partitions = new Map<DocumentTableGridCell, Array<{ blocks: DocumentBlock[]; start: number }>>()
  for (let row = 0; row < command.values.length; row++) for (let column = 0; column < command.values[row]!.length; column++) {
    const logicalRow = range.startRow + row, logicalColumn = range.startColumn + column, owner = grid.cellAt(logicalRow, logicalColumn)!
    const text = command.values[row]![column] ?? ''
    if (owner.cell.mergeOrigin) {
      let parts = partitions.get(owner)
      if (!parts) {
        const split = documentTableSplitContents(grid, owner, occupied ??= new Set(grid.anchors.map(item => item.cell.id)))
        if (!split) throw new RangeError('合并格的正文边界已改变，请先拆分再粘贴')
        let cursor = 0
        parts = split.map(part => {
          const start = cursor
          cursor += part.blocks.length
          return { blocks: part.blocks, start }
        })
        partitions.set(owner, parts)
      }
      const index = (logicalRow - owner.row) * owner.colSpan + logicalColumn - owner.column
      const part = parts[index]!
      const view = { ...owner, cell: { ...owner.cell, blocks: part.blocks } }
      edited.push({ owner: view, text, slot: { owner, start: part.start, index } })
    } else if (owner.row !== logicalRow || owner.column !== logicalColumn) {
      if (text) throw new RangeError('粘贴数据包含合并覆盖位置的独立内容，请先取消合并')
    } else edited.push({ owner, text })
  }
  return edited

}

/** Reuse the cell text planner's actual ranges; a facade/UI selection can address a different cell. */
export function documentTableTextInputEdits(model: DocumentModel,
  command: Extract<DocumentTableCommand, { id: 'doc.command.table-set-cell-text' | 'doc.command.table-set-range-text' }>,
  target: DocumentTableMutationTarget): DocumentContentControlBindingOriginTextEdit[] {
  const block = findDocumentBlock(model, target.blockId), table = block && tableForBlock(block)
  if (!table) throw new RangeError('表格输入的实际目标不存在。')
  const grid = documentTableGrid(table), paragraphs = documentTextFieldParagraphs(model), origins = documentTableTextOriginCells(model, paragraphs)
  const edits: TableTextEdit[] = command.id === 'doc.command.table-set-cell-text'
    ? [tableCellTextEdit(grid, command)] : tableRangeTextEdits(grid, target.range, command)
  const planned = edits.map(edit => {
    if (typeof edit.text !== 'string') throw new TypeError('表格输入的实际值必须是文本。')
    const origin = origins.find(origin => origin.tableId === target.blockId && origin.cell === (edit.slot?.owner.cell ?? edit.owner.cell))
    if (!origin) throw new RangeError('表格输入的原始单元格身份不存在。')
    const ids = new Set(allBlocks(documentTableCellBlocks(edit.owner.cell)).map(block => block.id))
    const inputs = paragraphs.filter(paragraph => ids.has(paragraph.block.id)), first = inputs[0], last = inputs.at(-1)
    const value = edit.text.replace(/\r\n?/g, '\n'), tableCell = { tableId: target.blockId, cellId: edit.owner.cell.id,
      row: edit.owner.row, column: edit.owner.column, order: origin.order, value,
      ...(edit.slot ? { slotIndex: edit.slot.index } : {}) }
    if (first && last) return { startOffset: first.absoluteStart, endOffset: last.absoluteEnd, text: value, tableCell }
    const preceding = edit.slot ? new Set(allBlocks(edit.slot.owner.cell.blocks.slice(0, edit.slot.start)).map(block => block.id)) : undefined
    const offset = preceding ? paragraphs.filter(paragraph => preceding.has(paragraph.block.id)).length : 0
    const following = paragraphs[origin.paragraphIndex + offset], previous = paragraphs.at(-1), at = following?.absoluteStart ?? previous?.absoluteEnd ?? 0
    // A newly materialized paragraph contributes a delimiter absent from a non-text cell.
    return { startOffset: at, endOffset: at, text: following ? value + '\n' : previous ? '\n' + value : value, tableCell }
  })
  if (!paragraphs.length) {
    const ordered = [...planned].sort((a, b) => a.tableCell.order - b.tableCell.order || (a.tableCell.slotIndex ?? 0) - (b.tableCell.slotIndex ?? 0))
    for (const edit of ordered.slice(0, -1)) edit.text += '\n'
  }
  return planned
}

function setCellText(model: DocumentModel, blockId: string, grid: DocumentTableGrid, row: number, column: number, text: string, marks?: Extract<DocumentTableCommand, { id: 'doc.command.table-set-range-text' }>['marks'], edit?: TableTextEdit): DocumentSelection {
  const owner = edit?.owner ?? grid.cellAt(row, column)
  if (!owner || typeof text !== 'string') throw new RangeError('表格单元格或文本无效')
  assertCellTextEditable(model, owner, text)
  const normalized = text.replace(/\r\n?/g, '\n'), before = cloneModel(model), source = documentTextFieldParagraphs(before)
  const ids = new Set(allBlocks(documentTableCellBlocks(owner.cell)).map(block => block.id)), inputs = source.filter(paragraph => ids.has(paragraph.block.id))
  const first = inputs[0], last = inputs.at(-1)
  if (!marks && isTableCellTextNoop(owner.cell, inputs, normalized)) {
    if (edit?.slot && last) return collapsedSelection({ ...documentTableCellTarget(blockId, edit.slot.owner, last.block.id), offset: last.text.length })
    return documentTableSelectionForCell(model, blockId, row, column, normalized.length)
  }
  const template = first?.block ?? createParagraph(), parts = normalized.split('\n'), outputs: DocumentBlock[] = parts.map((_line, lineIndex) => ({
    ...(lineIndex === 0 ? cloneModel(template) : createParagraph()), style: { ...template.style },
    runs: [], metadata: lineIndex === 0 ? { ...template.metadata } : {},
  }))
  const { id: _id, text: _text, metadata: _metadata, href: _href, ...appearance } = (template.runs[0] as DocumentRun | undefined) ?? createRun()
  for (const [lineIndex, output] of outputs.entries()) {
    output.runs = [createRun(parts[lineIndex]!, { ...appearance, ...marks })]
    delete output.metadata.html
    delete output.metadata.codeBlock
    delete output.metadata.latexFormulaBlock
    if (readOfficeEmbeddedDocBlock(output.metadata)) clearDocumentEmbeddedCarrier(output)
  }
  if (first && last) {
    assertTextRangeEditable(model, first.absoluteStart, last.absoluteEnd)
    if (documentTextFieldRanges(before).some(range => documentFieldLocked(range.field) && (range.absoluteStart === range.absoluteEnd
      ? range.absoluteStart >= first.absoluteStart && range.absoluteEnd <= last.absoluteEnd
      : range.absoluteStart < last.absoluteEnd && range.absoluteEnd > first.absoluteStart))) throw new RangeError('单元格文本不能覆盖锁定字段')
    transformDocumentTextFieldsForBlockRangeEdit(inputs.map(paragraph => paragraph.block), 0, last.text.length, normalized, outputs, undefined, model)
  }
  if (edit?.slot) {
    const { owner: physical, start, index } = edit.slot
    const part = physical.cell.mergeOrigin!.cells[index]!
    physical.cell.blocks = [...physical.cell.blocks.slice(0, start), ...outputs,
      ...physical.cell.blocks.slice(start + owner.cell.blocks.length)]
    part.blockIds = outputs.map(block => block.id)
    delete part.inserted
  } else {
    owner.cell.blocks = outputs
    delete owner.cell.style.nativeContinuationContent
  }
  if (first && last) {
    transformContentControlsForBodyRangeEdit(model, source, first.absoluteStart, last.absoluteEnd, normalized.length, false)
    transformDocumentCommentAnchorsForBodyRangeEdit(model, source, documentTextFieldParagraphs(model), first.absoluteStart, last.absoluteEnd, normalized)
  }
  reconcileDocumentNotesAfterStructure(model, new Set(inputs.filter(paragraph => !outputs.some(block => block.id === paragraph.block.id)).map(paragraph => paragraph.block.id)))
  validateDocumentContentControlRanges(model); documentTextFieldRanges(model)
  const lastOutput = outputs.at(-1)!, current = documentTableGrid(tableForBlock(findDocumentBlock(model, blockId)!)!).cellAt(row, column)!
  return collapsedSelection({ ...documentTableCellTarget(blockId, current, lastOutput.id), offset: runText(lastOutput.runs).length })
}

function cellText(cell: DocumentCell): string {
  return allBlocks(documentTableCellBlocks(cell)).filter(isDocumentTextBlock).map(block => runText(block.runs)).join('\n')
}
function assertSortableTable(grid: DocumentTableGrid): void {
  // Local merges retain the covered slots (zero rowSpan in the source stream).
  // Native compact rows can instead contain one physical cell spanning several columns.
  if (grid.anchors.some(owner => owner.rowSpan > 1 || owner.colSpan > 1 && owner.cell.mergeOrigin)) {
    throw new RangeError('包含跨行或覆盖单元格的表格不能排序')
  }
}

function tableSortKey(text: string, type?: string): string | number {
  const value = text.trim()
  if (type === DocColumnType.Number || type === DocColumnType.Date) {
    const number = type === DocColumnType.Number ? Number(value) : Date.parse(value)
    return Number.isFinite(number) ? number : Number.POSITIVE_INFINITY
  }
  if (type === DocColumnType.Checkbox) return documentTableCheckboxChecked(value) ? 1 : 0
  return value
}

function sortTable(table: DocumentTable, grid: DocumentTableGrid, column: number, direction: 'ascending' | 'descending', locale?: string): void {
  assertSortableTable(grid)
  const header = Math.min(grid.rowCount, (table.headerRowCount ?? 0) + (table.titleRow ? 1 : 0))
  const type = table.columnTypes?.[column]?.type
  const sorted = table.rows.slice(header).map((row, offset) => {
    const cell = row.cells[column]
    return { row: header + offset, key: tableSortKey(cell ? cellText(cell) : '', type) }
  })
  sorted.sort((left, right) => {
    const comparison = typeof left.key === 'number' && typeof right.key === 'number'
      ? left.key - right.key : String(left.key).localeCompare(String(right.key), locale)
    return comparison ? (direction === 'descending' ? -comparison : comparison) : left.row - right.row
  })
  const order = [...Array.from({ length: header }, (_, row) => row), ...sorted.map(item => item.row)]
  if (order.every((row, index) => row === index)) return
  const mapped = new Map(order.map((oldRow, newRow) => [oldRow, newRow]))
  if (table.rowStyles) table.rowStyles = order.map(oldRow => table.rowStyles![oldRow] ?? {})
  rebuild(table, placements(grid).map(owner => ({ ...owner, row: mapped.get(owner.row)! })), order.map(oldRow => table.rows[oldRow]!))
}

function insertTitleRow(table: DocumentTable, grid: DocumentTableGrid, text: string): void {
  insertRows(table, grid, 0, 1, 0, true)
  const created = documentTableGrid(table)
  if (created.columnCount > 1) mergeCells(table, created, { startRow: 0, endRow: 0, startColumn: 0, endColumn: created.columnCount - 1 })
  table.titleRow = true
  const title = table.rows[0]!.cells[0]!
  const paragraph = createParagraph(text)
  paragraph.style.align = 'center'
  title.blocks = [paragraph]
  const origin = title.mergeOrigin
  if (origin) {
    origin.cells = origin.cells.map((part, index) => index === 0 ? { ...part, blockIds: [paragraph.id] }
      : { ...part, blockIds: [], inserted: true })
  }
}

/** A topology projection shares untouched text and never mutates the source. */
function tableFieldProjection(model: DocumentModel, block: DocumentBlock, command: DocumentTableCommand, target: DocumentTableMutationTarget) {
  const table = tableForBlock(block)!, source = documentTextFieldParagraphs(model)
  const ids = new Set(allBlocks([block]).map(child => child.id)), body = source.map(paragraph => paragraph.block)
  const owned = body.filter(paragraph => ids.has(paragraph.id)), first = body.findIndex(paragraph => ids.has(paragraph.id))
  const transformedFieldIds = new Set<string>()
  if (command.id === 'doc.command.table-move') {
    if (command.targetOffset !== undefined) {
      const point = documentPointAtClampedBodyOffset(model, command.targetOffset), destinationId = point.cellBlockId ?? point.blockId
      const flat = body.map(paragraph => ({ ...paragraph, metadata: { ...paragraph.metadata } })), destination = flat.find(paragraph => paragraph.id === destinationId)!
      const tail = createParagraph(); tail.style = { ...destination.style }; tail.runs = sliceRuns(destination.runs, point.offset)
      const shell: DocumentModel = { ...model, blocks: flat }
      for (const field of documentTextFieldRanges(model)) transformedFieldIds.add(field.field.id)
      transformDocumentTextFieldsForBlockRangeEdit([destination], point.offset, point.offset, '\n', [destination, tail], undefined, shell)
      destination.runs = sliceRuns(destination.runs, 0, point.offset)
      const moving = flat.filter(paragraph => ids.has(paragraph.id)), remaining = flat.filter(paragraph => !ids.has(paragraph.id))
      remaining.splice(remaining.indexOf(destination) + 1, 0, ...moving, tail)
      return { paragraphs: documentTextFieldParagraphs({ blocks: remaining }), transformedFieldIds }
    }
    if (!command.targetBlockId) return undefined
    const destination = findDocumentBlock(model, command.targetBlockId)!, destinationIds = new Set(allBlocks([destination]).map(child => child.id))
    const remaining = body.filter(paragraph => !ids.has(paragraph.id)), indices = remaining.flatMap((paragraph, index) => destinationIds.has(paragraph.id) ? [index] : [])
    // Non-text objects still have a structural position in the source DFS.
    // Reordering across them must validate the same paragraph order as execute.
    const ordered = allBlocks(model.blocks).filter(child => !ids.has(child.id)), rank = new Map(ordered.map((child, index) => [child.id, index]))
    const destinationRank = rank.get(destination.id)!
    const at = indices.length ? command.position === 'after' ? indices.at(-1)! + 1 : indices[0]!
      : remaining.reduce((total, paragraph) => total + ((rank.get(paragraph.id) ?? Number.POSITIVE_INFINITY) < destinationRank ? 1 : 0), 0)
    remaining.splice(at, 0, ...owned)
    return { paragraphs: documentTextFieldParagraphs({ blocks: remaining }), transformedFieldIds }
  }
  if (!owned.length || first < 0) return undefined
  const copy: DocumentTable = { ...table,
    rows: table.rows.map(row => ({ ...row, cells: row.cells.map(cell => ({ ...cell, style: { ...cell.style,
      ...(cell.style.nativeContinuationContent ? { nativeContinuationContent: Object.fromEntries(Object.entries(cell.style.nativeContinuationContent).map(([offset, content]) => [offset, { ...content, blocks: [...content.blocks] }])) } : {}) }, blocks: [...cell.blocks] })) })),
    columnWidths: table.columnWidths && [...table.columnWidths], columnTypes: table.columnTypes && { ...table.columnTypes },
    rowStyles: table.rowStyles && [...table.rowStyles], style: table.style && { ...table.style },
  }
  const grid = documentTableGrid(copy), range = target.range
  let remove = false
  switch (command.id) {
    case 'doc.command.table-insert-row': {
      const row = command.row ?? (command.position === 'before' ? range.startRow : range.endRow)
      insertRows(copy, grid, row + (command.position === 'after' ? 1 : 0), count(command.count), row); break
    }
    case 'doc.command.table-insert-column': {
      const column = command.column ?? (command.position === 'before' ? range.startColumn : range.endColumn)
      insertColumns(copy, grid, column + (command.position === 'after' ? 1 : 0), count(command.count), column, documentUsesModernFlavor(model)); break
    }
    case 'doc.command.table-delete-rows':
      if (range.startRow === 0 && range.endRow === grid.rowCount - 1) remove = true
      else deleteRows(copy, grid, range.startRow, range.endRow)
      break
    case 'doc.command.table-delete-columns':
      if (range.startColumn === 0 && range.endColumn === grid.columnCount - 1) remove = true
      else deleteColumns(copy, grid, range.startColumn, range.endColumn)
      break
    case 'doc.command.table-delete': remove = true; break
    case 'doc.command.table-merge-cells': mergeCells(copy, grid, range); break
    case 'doc.command.table-unmerge-cells': unmergeCells(copy, grid, range); break
    case 'doc.command.table-move-rows': moveAxis(copy, grid, 'row', command.fromRow ?? range.startRow, count(command.count ?? range.endRow - range.startRow + 1), command.toRow, command.position); break
    case 'doc.command.table-move-columns': moveAxis(copy, grid, 'column', command.fromColumn ?? range.startColumn, count(command.count ?? range.endColumn - range.startColumn + 1), command.toColumn, command.position); break
    case 'doc.command.table-insert-title-row': insertTitleRow(copy, grid, command.text ?? ''); break
    case 'doc.command.table-sort': sortTable(copy, grid, command.column ?? range.startColumn, command.direction, command.locale); break
    default: return undefined
  }
  if (!remove) documentTableGrid(copy)
  const paragraphs = remove ? [] : documentTextFieldParagraphs({ blocks: [{ ...block, metadata: { ...block.metadata, table: copy } }] }).map(paragraph => paragraph.block)
  body.splice(first, owned.length, ...paragraphs)
  return { paragraphs: documentTextFieldParagraphs({ blocks: body }), transformedFieldIds }
}

/** Shared preflight for Ribbon, Canvas, Facade and the detached mutation planner. */
function withSelectedInsertCount(command: DocumentTableCommand, selection: DocumentSelection | undefined, target: DocumentTableMutationTarget): DocumentTableCommand {
  if (command.id !== 'doc.command.table-insert-row' && command.id !== 'doc.command.table-insert-column') return command
  if (command.count !== undefined || !command.range && selection?.tableSelection?.tableId !== target.blockId) return command
  const range = target.range
  const amount = command.id === 'doc.command.table-insert-row' ? range.endRow - range.startRow + 1 : range.endColumn - range.startColumn + 1
  return { ...command, count: amount }
}

export function assertDocumentTableMutation(model: DocumentModel, _selection: DocumentSelection | undefined, command: DocumentTableCommand, target: DocumentTableMutationTarget, context: DocumentPermissionContext): void {
  command = withSelectedInsertCount(command, _selection, target)
  const block = findDocumentBlock(model, target.blockId), table = block && tableForBlock(block)
  if (!block || !table) throw new RangeError('表格已不存在')
  const grid = documentTableGrid(table), range = target.range
  assertDocumentTableRange(grid, range)
  if ('position' in command && command.position !== undefined && command.position !== 'before' && command.position !== 'after') throw new TypeError('表格插入或移动位置无效')
  if ('scope' in command && command.scope !== undefined && command.scope !== 'table' && command.scope !== 'selection') throw new TypeError('表格样式作用域无效')
  assertDocumentPermission(model.permissionRules ?? [], context, 'edit', documentTablePermissionTargets(model, grid, target, command))
  const modern = documentUsesModernFlavor(model)
  const validateMove = (axis: 'row' | 'column', from: number, to: number, amount: number, position: 'before' | 'after') => {
    const size = axis === 'row' ? grid.rowCount : grid.columnCount
    index(from, size, '移动源'); index(to, size, '移动目标'); count(amount)
    if (from + amount > size) throw new RangeError('移动的表格行列数量超出范围')
    if (to < from || to >= from + amount) for (const boundary of [from, from + amount, to + (position === 'after' ? 1 : 0)]) assertAxisBoundary(grid, boundary, axis)
  }
  switch (command.id) {
    case 'doc.command.table-insert-row':
      index(command.row ?? (command.position === 'before' ? range.startRow : range.endRow), grid.rowCount, '插入行'); count(command.count)
      if (grid.rowCount + count(command.count) > 10_000 || (grid.rowCount + count(command.count)) * grid.columnCount > 1_000_000 || count(command.count) * grid.columnCount > 250000) throw new RangeError('表格插行超出解析、写出或单次单元格内存预算')
      break
    case 'doc.command.table-insert-column':
      index(command.column ?? (command.position === 'before' ? range.startColumn : range.endColumn), grid.columnCount, '插入列'); count(command.count)
      if (grid.columnCount + count(command.count) > 512 || (grid.columnCount + count(command.count)) * grid.rowCount > 1_000_000 || count(command.count) * grid.rowCount > 250000) throw new RangeError('表格插列超出解析、写出或单次单元格内存预算')
      break
    case 'doc.command.table-merge-cells': if (!documentTableMergeState(grid, range).canMergeCells) throw new RangeError('合并需要至少两个未合并的单元格，选区不能包含合并格'); break
    case 'doc.command.table-unmerge-cells': if (!documentTableMergeState(grid, range).canUnmergeCells) throw new RangeError('选区左上角没有合并单元格'); break
    case 'doc.command.table-move-rows': validateMove('row', command.fromRow ?? range.startRow, command.toRow, command.count ?? range.endRow - range.startRow + 1, command.position); break
    case 'doc.command.table-move-columns': validateMove('column', command.fromColumn ?? range.startColumn, command.toColumn, command.count ?? range.endColumn - range.startColumn + 1, command.position); break
    case 'doc.command.table-move': {
      const destination = command.targetOffset !== undefined ? documentPointAtClampedBodyOffset(model, command.targetOffset) : undefined
      const destinationId = destination?.cellBlockId ?? destination?.blockId ?? command.targetBlockId
      if (destinationId && allBlocks([block]).some(child => child.id === destinationId)) throw new RangeError('表格不能移动到自身或后代内部')
      if (destinationId && !findDocumentBlock(model, destinationId)) throw new RangeError('表格移动目标已不存在')
      if (destination) {
        assertDocumentTextSelectionEditable(model, collapsedSelection(destination))
        const tail = createParagraph(), controls: DocumentModel = { ...model, contentControls: getDetachedControls(model) }
        transformContentControlsForBlockEdit(controls, destinationId!, destination.offset, destination.offset, 0, { blockId: tail.id, firstBreakOffset: destination.offset, lastParagraphOffset: destination.offset })
      }
      for (const value of [command.deltaX, command.deltaY, command.inlineOffsetX]) if (value !== undefined && !Number.isFinite(value)) throw new RangeError('表格移动距离必须是有限 CSS px')
      if (command.pagePosition !== undefined && (!command.pagePosition || !Number.isFinite(command.pagePosition.x)
        || !Number.isFinite(command.pagePosition.y))) throw new RangeError('表格移动的分页位置无效')
      if (table.style?.positioning && (command.deltaX || command.deltaY)) {
        moveDocumentTablePositioning(table.style.positioning, command.deltaX ?? 0, command.deltaY ?? 0, command.pagePosition)
      }
      break
    }
    case 'doc.command.table-resize-row': {
      const start = command.row === undefined ? range.startRow : index(command.row, grid.rowCount, '尺寸行'), end = command.row === undefined ? range.endRow : start
      assertDocumentTableRowPropertiesPatch(table, Array.from({ length: end - start + 1 }, (_, offset) => start + offset), command)
      break
    }
    case 'doc.command.table-resize-column':
      dimension(command.width); if (command.column !== undefined) index(command.column, grid.columnCount, '尺寸列')
      if (command.widths !== undefined && (!Array.isArray(command.widths) || command.widths.length !== grid.columnCount || command.widths.some(width => !Number.isFinite(width) || width <= 0))) throw new RangeError('表格测量列宽与逻辑列数不一致')
      break
    case 'doc.command.table-distribute-rows': if (command.heights && (command.heights.length !== grid.rowCount || command.heights.some(height => !Number.isFinite(height) || height <= 0))) throw new RangeError('表格测量行高与逻辑行数不一致'); break
    case 'doc.command.table-set-background': assertDocumentTableColor(command.color); break
    case 'doc.command.table-set-border':
      if (!DOCUMENT_TABLE_BORDER_PRESETS.includes(command.preset)) throw new TypeError('表格边框预设无效')
      if (command.replacePreset !== undefined && typeof command.replacePreset !== 'boolean') throw new TypeError('表格边框替换参数无效')
      if (command.borderPatch !== undefined) {
        if (command.border !== undefined) throw new TypeError('表格边框完整值与局部更改不能同时提供')
        assertDocumentTableBorderPatch(command.borderPatch)
      } else assertDocumentTableBorder(command.border ?? DOCUMENT_TABLE_DEFAULT_BORDER)
      break
    case 'doc.command.table-set-border-color': assertDocumentTableColor(command.color); break
    case 'doc.command.table-set-border-width': if (!Number.isFinite(command.width) || command.width < 0) throw new RangeError('表格边框宽度无效'); break
    case 'doc.command.table-set-border-style': if (!['solid', 'dot', 'dash'].includes(command.style)) throw new TypeError('表格边框样式无效'); break
    case 'doc.command.table-set-vertical-align': if (!['top', 'center', 'bottom'].includes(command.value)) throw new TypeError('表格单元格垂直对齐无效'); break
    case 'doc.command.table-set-text-align': if (!['left', 'center', 'right', 'justify'].includes(command.value)) throw new TypeError('表格文字对齐无效'); break
    case 'doc.command.table-set-align':
      if (modern) throw new RangeError('整表对齐适用于传统分页文档')
      if (!['left', 'center', 'right'].includes(command.value)) throw new TypeError('整表对齐无效')
      break
    case 'doc.command.table-set-cell-margin':
      if (command.marginPatch !== undefined) {
        if (command.margin !== undefined) throw new TypeError('表格边距完整值与局部更改不能同时提供')
        assertDocumentTableMarginPatch(command.marginPatch)
      } else if (command.margin === undefined) throw new TypeError('表格边距值缺失')
      else if (command.margin !== null) assertDocumentTableMargin(command.margin)
      break
    case 'doc.command.table-set-cell-text': {
      const edit = tableCellTextEdit(grid, command), owner = edit.owner
      if (command.optionId !== undefined) {
        const config = table.columnTypes?.[edit.slot ? command.column : owner.column], option = config?.dropdownOptions?.find(option => option.id === command.optionId)
        if (config?.type !== DocColumnType.Dropdown || !option || option.label !== command.text) throw new RangeError('表格下拉选项与当前列类型不一致')
      }
      assertCellTextEditable(model, owner, command.text)
      break
    }
    case 'doc.command.table-set-range-text':
      for (const edit of tableRangeTextEdits(grid, range, command)) assertCellTextEditable(model, edit.owner, edit.text)
      break
    case 'doc.command.table-set-header-row-count':
      if (!Number.isSafeInteger(command.count) || command.count < 0 || command.count > grid.rowCount) throw new RangeError('表格表头行数无效')
      break
    case 'doc.command.table-insert-title-row':
      if (table.titleRow) throw new RangeError('表格已包含标题行')
      if (grid.rowCount >= 10_000 || (grid.rowCount + 1) * grid.columnCount > 1_000_000 || grid.columnCount > 250_000) throw new RangeError('表格标题行超出解析与写出预算')
      if (command.text !== undefined && typeof command.text !== 'string') throw new TypeError('表格标题必须是文本')
      break
    case 'doc.command.table-set-column-type': index(command.column ?? range.startColumn, grid.columnCount, '类型列'); assertDocumentTableColumnType(command.config); break
    case 'doc.command.table-sort':
      index(command.column ?? range.startColumn, grid.columnCount, '排序列')
      if (command.direction !== 'ascending' && command.direction !== 'descending') throw new TypeError('表格排序方向无效')
      if (command.locale !== undefined && typeof command.locale !== 'string') throw new TypeError('表格排序语言无效')
      assertSortableTable(grid); break
    case 'doc.command.table-set-style':
      assertDocumentTableStylePatch(command.patch)
      if (command.patch.columnWidths && command.patch.columnWidths.length !== grid.columnCount) throw new RangeError('表格测量列宽与逻辑列数不一致')
      if (modern && command.patch.align !== undefined) throw new RangeError('整表对齐适用于传统分页文档')
      break
  }
  if (['doc.command.table-delete', 'doc.command.table-delete-rows', 'doc.command.table-delete-columns'].includes(command.id)) {
    const axis = command.id === 'doc.command.table-delete-rows' ? 'row' : 'column'
    const start = axis === 'row' ? range.startRow : range.startColumn
    const end = axis === 'row' ? range.endRow : range.endColumn
    const ids = new Set<string>()
    if (!_selection && command.id === 'doc.command.table-delete') ids.add(block.id)
    const include = (blocks: readonly DocumentBlock[]) => { for (const child of allBlocks(blocks)) ids.add(child.id) }
    let occupied: Set<string> | undefined
    for (const owner of grid.anchors) {
      const { cell } = owner, first = owner[axis], last = first + (axis === 'row' ? owner.rowSpan : owner.colSpan) - 1
      if (command.id === 'doc.command.table-delete' || first >= start && last <= end) {
        include(documentTableCellBlocks(cell))
      } else if (first <= end && last >= start) {
        if (cell.mergeOrigin && !cell.style.nativeContinuationContent && !cell.style.nativeContinuations) {
          // Match the trim fallback. An unpartitionable local owner retains every live paragraph.
          const parts = documentTableSplitContents(grid, owner, occupied ??= new Set(grid.anchors.map(item => item.cell.id)))
          parts?.forEach((part, index) => {
            if (documentTableMergeSlotRemoved(owner, index, axis, start, end)) include(part.blocks)
          })
        } else if (axis === 'row') {
          if (first >= start) include(cell.blocks)
          for (const entry of documentTableContinuationEntries(cell)) {
            if (first + entry.offset >= start && first + entry.offset <= end) include(entry.content.blocks)
          }
        }
      }
    }
    if (!_selection) {
      if (model.drawingState?.groups.some(group => group.members.some(ref => ref.kind === DocDrawingKind.Image && ids.has(ref.id)))) {
        throw new RangeError('删除行列前请先解除涉及的图片组合。')
      }
      if (allBlocks([block]).some(child => ids.has(child.id) && documentNoteBodyMarkerCollection(child)?.markers.length)) {
        throw new RangeError('删除行列前需要保留显式注释编号。')
      }
      if ([...(model.shapes ?? []), ...(model.charts ?? [])].some(item => ids.has(item.placement.anchor.paragraphId))) {
        throw new RangeError('删除行列前需要重新定位锚定的绘图。')
      }
    }
    // A surviving row shell can change its paragraph fallback; reconciliation checks the complete row identities/locks.
    if (model.contentControls?.some(control => !control.tableRowRange && ids.has(control.blockId)
      && ['controlLocked', 'sdtLocked', 'sdtContentLocked'].includes(control.lock ?? ''))) throw new RangeError('表格选区包含锁定内容控件')
  }
  const projection = tableFieldProjection(model, block, command, target)
  if (projection) planDocumentTableFieldAnchors(model, projection.paragraphs, projection.transformedFieldIds)
}

function getDetachedControls(model: DocumentModel) { return model.contentControls?.map(control => cloneModel(control)) }

function applyMutation(model: DocumentModel, selection: DocumentSelection | undefined, command: DocumentTableCommand, target: DocumentTableMutationTarget): { selection: DocumentSelection | undefined; structural: boolean; transformedFieldIds?: ReadonlySet<string>; mapColumn?: (column: number) => number | undefined } {
  const block = findDocumentBlock(model, target.blockId)!, table = tableForBlock(block)!, grid = documentTableGrid(table), range = target.range
  assertDocumentTableRange(grid, range)
  const contentBefore = JSON.stringify(model)
  let mapColumn: ((column: number) => number | undefined) | undefined
  let next = selection, structural = false, transformedFieldIds: ReadonlySet<string> | undefined
  const originalAncestors = documentBlockAncestry(model, block.id) ?? []
  const selected = () => tableMutationCells(grid, range, command)
  switch (command.id) {
    case 'doc.command.table-insert-row': {
      const sourceRow = index(command.row ?? (command.position === 'before' ? range.startRow : range.endRow), grid.rowCount, '插入行')
      const at = sourceRow + (command.position === 'after' ? 1 : 0)
      insertRows(table, grid, at, count(command.count), sourceRow)
      if (selection) next = documentTableSelectionForCell(model, block.id, at, range.startColumn)
      structural = true; break
    }
    case 'doc.command.table-insert-column': {
      const sourceColumn = index(command.column ?? (command.position === 'before' ? range.startColumn : range.endColumn), grid.columnCount, '插入列')
      const at = sourceColumn + (command.position === 'after' ? 1 : 0)
      const amount = count(command.count)
      insertColumns(table, grid, at, amount, sourceColumn, documentUsesModernFlavor(model))
      mapColumn = column => column < at ? column : column + amount
      if (selection) next = documentTableSelectionForCell(model, block.id, range.startRow, at)
      structural = true; break
    }
    case 'doc.command.table-delete-rows': {
      if (range.startRow === 0 && range.endRow === grid.rowCount - 1) next = deleteTable(model, block)
      else { deleteRows(table, grid, range.startRow, range.endRow); if (selection) next = documentTableSelectionForCell(model, block.id, Math.min(range.startRow, table.rows.length - 1), range.startColumn) }
      structural = true; break
    }
    case 'doc.command.table-delete-columns': {
      if (range.startColumn === 0 && range.endColumn === grid.columnCount - 1) next = deleteTable(model, block)
      else {
        const { startColumn, endColumn } = range, amount = endColumn - startColumn + 1
        if (table.style) delete table.style.nativeGridTwips
        deleteColumns(table, grid, startColumn, endColumn)
        if (selection) next = documentTableSelectionForCell(model, block.id, range.startRow, Math.min(startColumn, grid.columnCount - amount - 1))
      }
      structural = true; break
    }
    case 'doc.command.table-delete': {
      if (selection) next = deleteTable(model, block)
      else {
        // Empty note bodies and object-only cells are legal. Do not synthesize
        // a paragraph just to reuse the body editor's caret fallback.
        const container = findDocumentBlockContainer(model, block.id), at = container?.indexOf(block) ?? -1
        if (!container || at < 0) throw new RangeError('无法确定注释表格所属的块容器。')
        container.splice(at, 1)
      }
      structural = true; break
    }
    case 'doc.command.table-merge-cells': mergeCells(table, grid, range); if (selection) next = documentTableSelectionForCell(model, block.id, range.startRow, range.startColumn); structural = true; break
    case 'doc.command.table-unmerge-cells': unmergeCells(table, grid, range); structural = true; break
    case 'doc.command.table-move-rows': moveAxis(table, grid, 'row', command.fromRow ?? range.startRow, count(command.count ?? range.endRow - range.startRow + 1), command.toRow, command.position); structural = true; break
    case 'doc.command.table-move-columns': {
      const mapping = moveAxis(table, grid, 'column', command.fromColumn ?? range.startColumn,
        count(command.count ?? range.endColumn - range.startColumn + 1), command.toColumn, command.position)
      if (mapping) mapColumn = column => mapping.get(column)
      structural = true; break
    }
    case 'doc.command.table-move': {
      if (command.targetOffset !== undefined) {
        const insertion = insertDocumentBlocksAtPoint(model, documentPointAtClampedBodyOffset(model, command.targetOffset), [block], block)
        transformedFieldIds = insertion.transformedFieldIds
      } else if (command.targetBlockId) {
        if (allBlocks([block]).some(child => child.id === command.targetBlockId)) throw new RangeError('表格不能移动到自身或后代内部')
        const destination = findDocumentBlockContainer(model, command.targetBlockId), source = findDocumentBlockContainer(model, block.id)!
        if (!destination) throw new RangeError('表格移动目标已不存在')
        source.splice(source.indexOf(block), 1)
        destination.splice(destination.findIndex(child => child.id === command.targetBlockId) + (command.position === 'after' ? 1 : 0), 0, block)
        if (!documentTextFieldParagraphs({ blocks: source }).length) source.push(createParagraph())
      }
      if (table.style?.positioning && (command.deltaX || command.deltaY)) {
        table.style.positioning = moveDocumentTablePositioning(table.style.positioning,
          command.deltaX ?? 0, command.deltaY ?? 0, command.pagePosition)
      } else {
        if (command.deltaX) {
          const aligned = table.style?.align === 'center' || table.style?.align === 'right'
          let origin = table.style?.indent ?? 0
          if (aligned) {
            if (command.inlineOffsetX !== undefined) origin = command.inlineOffsetX
            else {
              const available = documentTableReferenceWidth(model, block.id)
              const width = documentTableColumnWidths(table, grid.columnCount, available).reduce((sum, value) => sum + value, 0)
              origin = documentTableHorizontalOffset(table, width, available, !documentUsesModernFlavor(model))
            }
          }
          table.style = { ...table.style, ...(aligned ? { align: 'left' as const } : {}), indent: origin + command.deltaX }
        }
        if (command.deltaY) table.style = { ...table.style, offsetY: (table.style?.offsetY ?? 0) + command.deltaY }
      }
      structural = true; break
    }
    case 'doc.command.table-resize-row': {
      const start = command.row === undefined ? range.startRow : index(command.row, grid.rowCount, '尺寸行'), end = command.row === undefined ? range.endRow : start
      applyDocumentTableRowPropertiesPatch(table, Array.from({ length: end - start + 1 }, (_, offset) => start + offset), command)
      break
    }
    case 'doc.command.table-resize-column': {
      const widths = command.widths ? [...command.widths] : documentTableProjectedColumns(grid, documentTableReferenceWidth(model, block.id))
      const start = command.column === undefined ? range.startColumn : index(command.column, grid.columnCount, '尺寸列'), end = command.column === undefined ? range.endColumn : start
      for (let column = start; column <= end; column++) widths[column] = dimension(command.width)
      if (table.style) {
        delete table.style.preferredWidth
        delete table.style.nativeGridTwips
      }
      table.columnWidths = widths; table.style = { ...table.style, width: widths.reduce((sum, width) => sum + width, 0), layout: 'fixed' }; break
    }
    case 'doc.command.table-distribute-rows': {
      if (command.heights && (command.heights.length !== grid.rowCount || command.heights.some(height => !Number.isFinite(height) || height <= 0))) throw new RangeError('表格测量行高与逻辑行数不一致')
      const rows = Array.from({ length: range.endRow - range.startRow + 1 }, (_, index) => range.startRow + index)
      const total = rows.reduce((sum, row) => sum + (command.heights?.[row] ?? documentTableRowProperties(table, row).height ?? 0), 0)
      applyDocumentTableRowPropertiesPatch(table, rows, { height: Math.max(1, total / rows.length), heightRule: 'atLeast' })
      break
    }
    case 'doc.command.table-distribute-columns': {
      // Only a sparse grid needs the host to resolve its missing tracks. A complete
      // grid remains in source units even when tblW scales it on the canvas.
      const available = documentTableReferenceWidth(model, block.id)
      const widths = table.style?.nativeGridTwips || !table.columnWidths?.length
        ? documentTableProjectedColumns(grid, available) : documentTableColumnWidths(table, grid.columnCount, available)
      const selectedWidths = widths.slice(range.startColumn, range.endColumn + 1)
      const width = Math.max(1, selectedWidths.reduce((sum, value) => sum + value, 0) / selectedWidths.length)
      if (selectedWidths.some(value => value !== width)) {
        if (table.style) delete table.style.nativeGridTwips
        widths.fill(width, range.startColumn, range.endColumn + 1)
        table.columnWidths = widths
      }
      break
    }
    case 'doc.command.table-set-background': {
      assertDocumentTableColor(command.color)
      const owners = command.scope === 'table' ? grid.anchors : selected()
      const area = command.scope === 'table' ? documentTableWholeRange(grid) : range
      if (command.scope === 'table') setCellBackground(table.style ??= {}, command.color)
      for (const owner of owners) editCellAppearance(grid, owner, area, style => setCellBackground(style, command.color))
      break
    }
    case 'doc.command.table-set-border': setBorders(grid, range, command); break
    case 'doc.command.table-set-border-color': assertDocumentTableColor(command.color); patchBorders(grid, range, { color: command.color ?? DOCUMENT_TABLE_DEFAULT_BORDER.color }); break
    case 'doc.command.table-set-border-width': if (!Number.isFinite(command.width) || command.width < 0) throw new RangeError('表格边框宽度无效'); patchBorders(grid, range, { width: command.width }); break
    case 'doc.command.table-set-border-style': if (!['solid', 'dot', 'dash'].includes(command.style)) throw new TypeError('表格边框样式无效'); patchBorders(grid, range, { style: command.style }); break
    case 'doc.command.table-set-vertical-align': {
      if (!['top', 'center', 'bottom'].includes(command.value)) throw new TypeError('表格单元格垂直对齐无效')
      for (const owner of selected()) editCellAppearance(grid, owner, range, style => { style.verticalAlign = command.value })
      break
    }
    case 'doc.command.table-set-text-align': {
      if (!['left', 'center', 'right', 'justify'].includes(command.value)) throw new TypeError('表格文字对齐无效')
      const ids = documentTableSelectedBlockIds(grid, range)
      for (const owner of selected()) for (const paragraph of allBlocks(documentTableCellBlocks(owner.cell))) {
        if (ids.has(paragraph.id) && isDocumentTextBlock(paragraph)) paragraph.style.align = command.value
      }
      break
    }
    case 'doc.command.table-set-align': {
      if (documentUsesModernFlavor(model)) throw new RangeError('整表对齐适用于传统分页文档')
      if (!['left', 'center', 'right'].includes(command.value)) throw new TypeError('整表对齐无效')
      table.style = { ...table.style, align: command.value }; break
    }
    case 'doc.command.table-set-cell-margin': {
      if (command.marginPatch !== undefined) {
        assertDocumentTableMarginPatch(command.marginPatch)
        const patch = Object.fromEntries(Object.entries(command.marginPatch).filter(([, value]) => value !== undefined))
        if (command.scope === 'table') { table.style ??= {}; table.style.cellMargin = { ...documentTableCellMargin(table), ...patch } }
        else for (const owner of selected()) editCellAppearance(grid, owner, range, (style, row) => {
          if (!style.margin || style.marginSides) {
            const direct = DOCUMENT_TABLE_BORDER_SIDES.filter(side => style.marginSides?.includes(side) || side in patch)
            if (direct.length === DOCUMENT_TABLE_BORDER_SIDES.length) delete style.marginSides
            else style.marginSides = direct
          }
          style.margin = { ...documentTableCellMargin(table, { ...owner.cell, style }, row), ...patch }
        })
      } else {
        if (command.margin === undefined) throw new TypeError('表格边距值缺失')
        if (command.margin !== null) assertDocumentTableMargin(command.margin)
        if (command.scope === 'table') { table.style ??= {}; if (command.margin === null) delete table.style.cellMargin; else table.style.cellMargin = { ...command.margin } }
        else {
          const margin = command.margin
          for (const owner of selected()) editCellAppearance(grid, owner, range, style => {
            delete style.marginSides
            if (margin === null) delete style.margin
            else style.margin = { ...margin }
          })
        }
      }
      break
    }
    case 'doc.command.table-set-cell-text': {
      const edit = tableCellTextEdit(grid, command)
      transformedFieldIds = new Set(documentTextFieldRanges(model).map(range => range.field.id))
      next = setCellText(model, block.id, grid, command.row, command.column, command.text, undefined, edit)
      setEditedOption(edit, command.optionId)
      structural = true; break
    }
    case 'doc.command.table-set-range-text': {
      const edits = tableRangeTextEdits(grid, range, command)
      transformedFieldIds = new Set(documentTextFieldRanges(model).map(range => range.field.id))
      for (const edit of [...edits].reverse()) {
        const result = setCellText(model, block.id, grid, edit.owner.row, edit.owner.column, edit.text, command.marks, edit)
        setEditedOption(edit)
        if (edit.owner === edits[0]?.owner && command.mode === 'replace') next = result
      }
      structural = true; break
    }
    case 'doc.command.table-set-header-row-count': {
      if (!Number.isSafeInteger(command.count) || command.count < 0 || command.count > grid.rowCount) throw new RangeError('表格表头行数无效')
      table.headerRowCount = command.count; break
    }
    case 'doc.command.table-insert-title-row': {
      insertTitleRow(table, grid, command.text ?? '')
      next = documentTableSelectionForCell(model, block.id, 0, 0); structural = true; break
    }
    case 'doc.command.table-set-column-type': {
      const column = index(command.column ?? range.startColumn, grid.columnCount, '类型列')
      assertDocumentTableColumnType(command.config)
      const config = cloneModel(command.config)
      const labels = new Map(config.type === DocColumnType.Dropdown ? config.dropdownOptions?.map(option => [option.id, option.label] as const) : [])
      let occupied: Set<string> | undefined
      for (const owner of grid.anchors) {
        if (column < owner.column || column >= owner.column + owner.colSpan) continue
        const origin = owner.cell.mergeOrigin
        if (origin) {
          const parts = documentTableSplitContents(grid, owner, occupied ??= new Set(grid.anchors.map(item => item.cell.id)))
          for (let index = column - owner.column; index < origin.cells.length; index += owner.colSpan) {
            const part = origin.cells[index]!, selected = part.selectedDropdownOptionId, content = parts?.[index]
            if (selected !== undefined && (!content || labels.get(selected) !== cellText({ ...owner.cell, blocks: content.blocks }))) {
              delete part.selectedDropdownOptionId
            }
          }
          if (owner.column === column && origin.cells[0]?.selectedDropdownOptionId === undefined) delete owner.cell.style.selectedDropdownOptionId
          continue
        }
        if (owner.column !== column) continue
        const selected = owner.cell.style.selectedDropdownOptionId
        if (selected !== undefined && labels.get(selected) !== cellText(owner.cell)) delete owner.cell.style.selectedDropdownOptionId
      }
      table.columnTypes = { ...table.columnTypes, [column]: config }
      break
    }
    case 'doc.command.table-sort': sortTable(table, grid, command.column ?? range.startColumn, command.direction, command.locale); structural = true; break
    case 'doc.command.table-set-style': applyDocumentTableStylePatch(table, grid, command.patch, documentTableReferenceWidth(model, block.id)); break
  }
  if (findDocumentBlock(model, block.id)) documentTableGrid(table)
  if (JSON.stringify(model) !== contentBefore) for (const ancestor of [...originalAncestors, ...(documentBlockAncestry(model, block.id) ?? [])]) delete ancestor.metadata.html
  return { selection: next && { anchor: clampPoint(model, next.anchor), focus: clampPoint(model, next.focus) }, structural, transformedFieldIds, mapColumn }
}

/** Grid edits supersede the original tcW of changed intervals. Retain an
 * untouched cell's unit even when its absolute column index moves. */
function reconcileNativeCellWidths(before: DocumentTableGrid, after: DocumentTableGrid, command: DocumentTableCommand): void {
  const previous = before.table.columnWidths, current = after.table.columnWidths
  if (!current || !after.anchors.some(owner => !!owner.cell.style.preferredWidth)) return
  const original = new Map(before.anchors.map(owner => [owner.cell.id, owner]))
  const restored = new Set<string>()
  if (command.id === 'doc.command.table-delete-columns') {
    for (const owner of before.anchors) for (const part of owner.cell.mergeOrigin?.cells ?? []) if (part.width) restored.add(part.id)
  }
  const twips = (widths: number[], owner: DocumentTableGridCell) => {
    let total = 0
    for (let index = owner.column; index < owner.column + owner.colSpan; index++) total += Math.round(widths[index]! * 15)
    return total
  }
  for (const owner of after.anchors) {
    if (!owner.cell.style.preferredWidth) continue
    const old = original.get(owner.cell.id), width = twips(current, owner)
    if (previous && old && old.colSpan === owner.colSpan && twips(previous, old) === width) continue
    if (owner.colSpan === 1 && owner.rowSpan === 1 && restored.has(owner.cell.id)) continue
    if (command.id === 'doc.command.table-unmerge-cells') {
      const merged = before.cellAt(owner.row, owner.column)
      if (merged?.cell.mergeOrigin) {
        const index = (owner.row - merged.row) * merged.colSpan + owner.column - merged.column
        if (merged.cell.mergeOrigin.cells[index]?.width) continue
      }
    }
    if (command.id === 'doc.command.table-unmerge-cells' && !old && previous) {
      const merged = before.cellAt(owner.row, owner.column)
      const source = merged?.cell.style.nativeContinuations as Record<number, Record<string, unknown>> | undefined
      if (merged?.colSpan === 1 && merged.rowSpan > 1 && merged.row < owner.row && owner.colSpan === 1
        && source?.[owner.row - merged.row]?.physicalBaseline && twips(previous, merged) === width) continue
    }
    owner.cell.style.preferredWidth = { type: 'dxa', value: width }
  }
}

/** The detached plan is shared by text editing and note objects. Only text
 * editing resolves a caret and rebases text endpoints after publication. */
function planTableMutation(before: DocumentModel, selection: DocumentSelection | undefined, command: DocumentTableCommand,
  target: DocumentTableMutationTarget, context: DocumentPermissionContext) {
  assertDocumentTableMutation(before, selection, command, target, context)
  const sourceBlock = findDocumentBlock(before, target.blockId)!, sourceGrid = documentTableGrid(tableForBlock(sourceBlock)!)
  assertDocumentTableRange(sourceGrid, target.range)
  const splitting = command.id === 'doc.command.table-unmerge-cells'
  if (splitting) target = { ...target, range: documentTableMergeState(sourceGrid, target.range).splitRange! }
  assertDocumentPermission(before.permissionRules ?? [], context, 'edit', documentTablePermissionTargets(before, sourceGrid, target, command))
  const model = cloneModel(before), result = applyMutation(model, selection, command, target)
  reconcileDocumentContentControlTableRows(before, model)
  reconcileDocumentContentControlBlockEdits(before, model, { selection, absorbAdjacentInsertions: false })
  if (result.structural) {
    reconcileDocumentTableAnchors(before, model, result.selection, result.transformedFieldIds,
      command.id === 'doc.command.table-set-cell-text' || command.id === 'doc.command.table-set-range-text')
  }
  reconcileDocumentEmbeddedEdits(before, model)
  const afterBlock = findDocumentBlock(model, target.blockId), afterGrid = afterBlock && tableForBlock(afterBlock) && documentTableGrid(tableForBlock(afterBlock)!)
  if (afterGrid && ['doc.command.table-insert-column', 'doc.command.table-delete-columns', 'doc.command.table-resize-column',
    'doc.command.table-distribute-columns', 'doc.command.table-merge-cells', 'doc.command.table-unmerge-cells',
    'doc.command.table-set-style'].includes(command.id)) reconcileNativeCellWidths(sourceGrid, afterGrid, command)
  const afterTargets = afterGrid ? documentTablePermissionTargets(model, afterGrid, { blockId: target.blockId,
    range: selectedCellsOnly(command) ? target.range : documentTableWholeRange(afterGrid) }, command) : []
  const previousCells = new Map(sourceGrid.anchors.map(owner => [owner.cell.id, owner.cell]))
  const changedCellTargets = afterGrid?.anchors.flatMap(owner => {
    const previous = previousCells.get(owner.cell.id)
    const styleChanged = JSON.stringify(previous?.style) !== JSON.stringify(owner.cell.style)
    if (command.id === 'doc.command.table-set-cell-text' || command.id === 'doc.command.table-set-range-text') {
      // Text writes also update the selected option ID. Check the edited slots
      // via afterTargets and the actual paragraphs via permissionTargetsForChangedBlocks.
      if (owner.cell.mergeOrigin && previous?.mergeOrigin) return []
    }
    const parts = selectedCellsOnly(command) && owner.cell.mergeOrigin && previous?.mergeOrigin
      && documentTableAppearanceSlots(afterGrid, owner)
    if (parts && previous?.mergeOrigin) {
      const original = previous.mergeOrigin.cells
      const changed = parts.flatMap((part, index) =>
        JSON.stringify(part.appearance) !== JSON.stringify(original[index]?.appearance) ? [index] : [])
      if (changed.length) {
        const contents = documentTableSplitContents(afterGrid, owner)
        if (contents) return changed.flatMap(index => allBlocks(contents[index]!.blocks)).flatMap(block =>
          [...permissionTargetsForBlock(before, block.id), ...permissionTargetsForBlock(model, block.id)])
      }
    }
    return styleChanged ? allBlocks(documentTableCellBlocks(owner.cell)).flatMap(block =>
      [...permissionTargetsForBlock(before, block.id), ...permissionTargetsForBlock(model, block.id)]) : []
  }) ?? []
  assertDocumentPermission(before.permissionRules ?? [], context, 'edit', [...permissionTargetsForChangedBlocks(before, model), ...afterTargets, ...changedCellTargets])
  return { model, result, afterGrid, target }
}

export function resolveDocumentNoteTableCommandTarget(before: DocumentModel, selection: DocumentTableViewSelection,
  command: DocumentNoteTableCommand, context: DocumentPermissionContext) {
  if (!command || !isDocumentNoteTableCommand(command) || textTargets(before).length) throw new RangeError('需要无文字注释的表格对象命令。')
  const view = resolveDocumentTableViewSelection(before, selection), { tableId, range } = view
  if (command.tableId !== undefined && command.tableId !== tableId || command.range !== undefined && (!command.range
    || command.range.startRow !== range.startRow || command.range.endRow !== range.endRow
    || command.range.startColumn !== range.startColumn || command.range.endColumn !== range.endColumn)) throw new RangeError('注释表格选区已变化。')
  if (command.id === 'doc.command.table-resize-row' && command.row !== undefined && (command.row < range.startRow || command.row > range.endRow)
    || command.id === 'doc.command.table-resize-column' && command.column !== undefined && (command.column < range.startColumn || command.column > range.endColumn)) {
    throw new RangeError('调整尺寸的行列不在注释表格选区中。')
  }
  const block = findDocumentBlock(before, tableId)!, grid = documentTableGrid(tableForBlock(block)!)
  const movingRows = command.id === 'doc.command.table-move-rows', movingColumns = command.id === 'doc.command.table-move-columns'
  const deletingRows = command.id === 'doc.command.table-delete-rows', deletingColumns = command.id === 'doc.command.table-delete-columns'
  const inserting = command.id === 'doc.command.table-insert-row' || command.id === 'doc.command.table-insert-column'
  if (inserting && (!['before', 'after'].includes(command.position)
    || command.id === 'doc.command.table-insert-row' && command.row !== undefined && (command.row < range.startRow || command.row > range.endRow)
    || command.id === 'doc.command.table-insert-column' && command.column !== undefined && (command.column < range.startColumn || command.column > range.endColumn))) {
    throw new RangeError('插入位置与当前注释表格选区不一致。')
  }
  if (movingRows || movingColumns || deletingRows || deletingColumns || inserting || command.id === 'doc.command.table-delete') {
    const review = documentRevisionState(before)
    if (isDocumentReviewOnly(before) || review.tracking || documentTracksWholeParagraphEdits(before) || review.tableRows?.some(change => change.tableId === tableId)) {
      throw new RangeError('注释表格行列编辑暂不支持绘图修订归档。')
    }
    if (deletingRows && range.endRow - range.startRow + 1 === grid.rowCount
      || deletingColumns && range.endColumn - range.startColumn + 1 === grid.columnCount) throw new RangeError('需要保留注释表格中的行和列。')
    if (movingRows || movingColumns) {
      const first = movingRows ? range.startRow : range.startColumn, last = movingRows ? range.endRow : range.endColumn
      const from = movingRows ? command.fromRow : command.fromColumn
      if (from !== undefined && from !== first || command.count !== undefined && command.count !== last - first + 1
        || !['before', 'after'].includes(command.position)) throw new RangeError('移动的行列与当前注释选区不一致。')
    }
  }
  if (command.id === 'doc.command.table-set-column-type' && command.column !== undefined
    && (command.column < range.startColumn || command.column > range.endColumn)) throw new RangeError('类型列不在注释表格选区中。')
  const source = { blockId: tableId, range }
  assertDocumentPermission(before.permissionRules ?? [], context, 'view', documentTablePermissionTargets(before, grid, source, command))
  return { view, source }
}

/** Use the same implicit count for the Ribbon, Canvas and command API. The
 * insertion dots pass an explicit count of one even for a multi-axis view. */
export function noteTableInsertCount(command: DocumentNoteTableCommand, range: DocumentTableCellRange): DocumentNoteTableCommand {
  if (command.id !== 'doc.command.table-insert-row' && command.id !== 'doc.command.table-insert-column' || command.count !== undefined) return command
  const count = command.id === 'doc.command.table-insert-row' ? range.endRow - range.startRow + 1 : range.endColumn - range.startColumn + 1
  return { ...command, count }
}

function remainingNoteTarget(model: DocumentModel, context: DocumentPermissionContext): DocumentNoteTableEditResult {
  for (const block of allBlocks(model.blocks)) {
    const table = block.type === DocBlockType.Table && tableForBlock(block)
    if (!table) continue
    const tableSelection = { tableId: block.id, kind: 'table' as const, range: documentTableWholeRange(documentTableGrid(table)) }
    if (resolveDocumentPermission(model.permissionRules ?? [], context, 'view', permissionTargetsForTableView(model, tableSelection)).allowed) {
      return { kind: 'table', tableSelection }
    }
  }
  const imageId = documentNoteImageTarget(model, context)
  return imageId ? { kind: 'image', imageId } : { kind: 'clear' }
}

export function prepareDocumentNoteTableEdit(before: DocumentModel, selection: DocumentTableViewSelection,
  command: Extract<DocumentNoteTableCommand, { id: 'doc.command.table-insert-row' | 'doc.command.table-insert-column' | 'doc.command.table-delete' }>,
  context: DocumentPermissionContext): { model: DocumentModel; result: DocumentNoteTableEditResult } {
  const { view, source } = resolveDocumentNoteTableCommandTarget(before, selection, command, context)
  const normalized = noteTableInsertCount(command, source.range)
  const { model, afterGrid, result } = planTableMutation(before, undefined, normalized, source, context)
  if (command.id === 'doc.command.table-delete') {
    reconcileDocumentDrawingOwners(before, model)
    return { model, result: remainingNoteTarget(model, context) }
  }
  if (!afterGrid) throw new RangeError('插入后的注释表格不存在。')
  // The old note had no text. Only paragraphs actually created in new cells
  // can receive input. A spanning original owner must remain untouched.
  const targets = textTargets(model)
  if (targets.length) {
    const preferred = targets.find(target => {
      if (target.blockId !== view.tableId || target.row === undefined || target.col === undefined) return false
      const owner = afterGrid.storedCell(target.row, target.col)
      if (!owner) return false
      const row = command.id === 'doc.command.table-insert-row'
      const start = row ? view.range.startColumn : view.range.startRow
      const origin = row ? owner.column : owner.row
      return origin <= start && start < origin + (row ? owner.colSpan : owner.rowSpan)
    }) ?? targets[0]!
    assertDocumentPermission(before.permissionRules ?? [], context, 'view', permissionTargetsForBlock(model, preferred.cellBlockId ?? preferred.blockId))
    return { model, result: { kind: 'text', selection: collapsedSelection({ ...preferred, offset: 0 }) } }
  }
  const moved = rebaseDocumentTableViewSelection(before, model, view, true, result.mapColumn)
  if (!moved) throw new RangeError('无法恢复插入后的注释表格选区。')
  const tableSelection = resolveDocumentTableViewSelection(model, moved)
  assertDocumentPermission(before.permissionRules ?? [], context, 'view', permissionTargetsForTableView(model, tableSelection))
  return { model, result: { kind: 'table', tableSelection } }
}

export function prepareDocumentNoteTableMutation(before: DocumentModel, selection: DocumentTableViewSelection,
  command: DocumentNoteTableCommand, context: DocumentPermissionContext) {
  const plan = prepareDocumentNoteTableStructure(before, selection, command, context)
  if (plan.result.kind !== 'table') throw new RangeError('该操作需要切换至文字编辑。')
  return { model: plan.model, tableSelection: plan.result.tableSelection, changed: plan.changed }
}

export function prepareDocumentNoteTableStructure(before: DocumentModel, selection: DocumentTableViewSelection,
  command: DocumentNoteTableCommand, context: DocumentPermissionContext): {
    model: DocumentModel; result: Extract<DocumentNoteTableEditResult, { kind: 'text' | 'table' }>; changed: boolean
  } {
  const { view, source } = resolveDocumentNoteTableCommandTarget(before, selection, command, context)
  const { model, afterGrid, target, result } = planTableMutation(before, undefined, command, source, context)
  if (!afterGrid) throw new RangeError('编辑后的注释表格不存在。')
  // A native span can lack per-cell origins. Splitting it, or exposing an
  // inserted slot in a local merge, creates actual editable paragraphs.
  const first = textTargets(model)[0]
  if (first) {
    if (command.id !== 'doc.command.table-unmerge-cells') throw new RangeError('该操作需要切换至文字编辑。')
    assertDocumentPermission(before.permissionRules ?? [], context, 'view', permissionTargetsForBlock(model, first.cellBlockId ?? first.blockId))
    return { model, result: { kind: 'text', selection: collapsedSelection({ ...first, offset: 0 }) }, changed: true }
  }
  const kind = command.id === 'doc.command.table-merge-cells' ? 'cell' : command.id === 'doc.command.table-unmerge-cells' ? 'range' : view.kind
  let next: DocumentTableViewSelection = { ...view, kind, range: target.range }
  if (command.id === 'doc.command.table-delete-rows' || command.id === 'doc.command.table-delete-columns') {
    reconcileDocumentDrawingOwners(before, model)
    const axis = command.id === 'doc.command.table-delete-rows' ? 'row' : 'column'
    next = { tableId: view.tableId, kind, range: documentTableSelectionAfterDeletion(view, axis, target.range, afterGrid) }
  } else if (command.id === 'doc.command.table-move-rows' || command.id === 'doc.command.table-move-columns') {
    const moved = rebaseDocumentTableViewSelection(before, model, view, true, result.mapColumn)
    if (!moved) throw new RangeError('无法恢复移动后的注释表格选区。')
    next = moved
  }
  const tableSelection = resolveDocumentTableViewSelection(model, next)
  assertDocumentPermission(before.permissionRules ?? [], context, 'view', documentTablePermissionTargets(model, afterGrid,
    { ...target, range: tableSelection.range }, command))
  return { model, result: { kind: 'table', tableSelection }, changed: JSON.stringify(before) !== JSON.stringify(model) }
}

/** Every mutation, anchor plan and permission check completes before the caller publishes the model. */
export function prepareDocumentTableMutation(before: DocumentModel, selection: DocumentSelection, command: DocumentTableCommand, target: DocumentTableMutationTarget, context: DocumentPermissionContext): DocumentTableMutationPlan {
  command = withSelectedInsertCount(command, selection, target)
  const planned = planTableMutation(before, selection, command, target, context)
  const { model, result, afterGrid } = planned
  target = planned.target
  const textSelection = result.selection
  if (!textSelection) throw new RangeError('表格编辑缺少原文字选区。')
  const merging = command.id === 'doc.command.table-merge-cells', splitting = command.id === 'doc.command.table-unmerge-cells'
  const view = selection.tableSelection
  if (view && afterGrid && view.tableId === target.blockId
    && (command.id === 'doc.command.table-insert-row' || command.id === 'doc.command.table-insert-column')) {
    // Shift each original endpoint. Inserting just outside the selected table
    // keeps the old cells selected, even when they no longer fill a whole axis.
    const row = command.id === 'doc.command.table-insert-row'
    const start = row ? 'startRow' : 'startColumn', end = row ? 'endRow' : 'endColumn'
    const explicit = command.id === 'doc.command.table-insert-row' ? command.row : command.column
    const at = (explicit ?? target.range[command.position === 'before' ? start : end]) + (command.position === 'after' ? 1 : 0)
    const amount = count(command.count), range = { ...view.range }
    if (range[start] >= at) range[start] += amount
    if (range[end] >= at) range[end] += amount
    const next = createDocumentTableViewSelection(model, target.blockId, range, view.kind, undefined, textSelection)
    return { model, selection: next, changed: JSON.stringify(before) !== JSON.stringify(model) }
  }
  if (view && afterGrid && view.tableId === target.blockId
    && (command.id === 'doc.command.table-delete-rows' || command.id === 'doc.command.table-delete-columns')) {
    const range = documentTableSelectionAfterDeletion(view, command.id === 'doc.command.table-delete-rows' ? 'row' : 'column', target.range, afterGrid)
    const whole = range.startRow === 0 && range.startColumn === 0 && range.endRow === afterGrid.rowCount - 1 && range.endColumn === afterGrid.columnCount - 1
    const kind = view.kind === 'row' || view.kind === 'column' || view.kind === 'cell' ? view.kind
      : whole ? 'table' : range.startRow === range.endRow && range.startColumn === range.endColumn ? 'cell' : 'range'
    const next = createDocumentTableViewSelection(model, target.blockId, range, kind, undefined, textSelection)
    return { model, selection: next, changed: JSON.stringify(before) !== JSON.stringify(model) }
  }
  if ((merging || splitting) && afterGrid && (selection.tableSelection?.tableId ?? selection.focus.blockId) === target.blockId) {
    const whole = target.range.startRow === 0 && target.range.startColumn === 0
      && target.range.endRow === afterGrid.rowCount - 1 && target.range.endColumn === afterGrid.columnCount - 1
    const next = createDocumentTableViewSelection(model, target.blockId, target.range, merging ? 'cell' : whole ? 'table' : 'range',
      undefined, textSelection)
    return { model, selection: next, changed: JSON.stringify(before) !== JSON.stringify(model) }
  }
  const tableSelection = command.id === 'doc.command.table-set-cell-text' || command.id === 'doc.command.table-set-range-text' && command.mode === 'replace' ? undefined
    : rebaseDocumentTableViewSelection(before, model, selection.tableSelection, result.structural,
      selection.tableSelection?.tableId === target.blockId ? result.mapColumn : undefined)
  return { model, selection: { anchor: clampPoint(model, textSelection.anchor), focus: clampPoint(model, textSelection.focus),
    ...(tableSelection ? { tableSelection } : {}) }, changed: JSON.stringify(before) !== JSON.stringify(model) }
}

function assertCellContentReplaceEditable(model: DocumentModel, owner: DocumentTableGridCell): void {
  const ids = new Set(allBlocks(documentTableCellBlocks(owner.cell)).map(block => block.id))
  assertDocumentContentControlBlocksEditable(model, ids)
  if (model.contentControls?.some(control => !control.tableRowRange && !control.blockRange && ids.has(control.blockId)
    && ['controlLocked', 'sdtLocked', 'contentLocked', 'sdtContentLocked'].includes(control.lock ?? ''))) {
    throw new RangeError('单元格粘贴不能覆盖锁定内容控件')
  }
  const paragraphs = documentTextFieldParagraphs(model), first = paragraphs.find(paragraph => ids.has(paragraph.block.id))
  const last = paragraphs.filter(paragraph => ids.has(paragraph.block.id)).at(-1)
  if (!first || !last) return
  assertTextRangeEditable(model, first.absoluteStart, last.absoluteEnd)
  if (documentTextFieldRanges(model).some(range => documentFieldLocked(range.field) && (range.absoluteStart === range.absoluteEnd
    ? range.absoluteStart >= first.absoluteStart && range.absoluteEnd <= last.absoluteEnd
    : range.absoluteStart < last.absoluteEnd && range.absoluteEnd > first.absoluteStart))) {
    throw new RangeError('单元格粘贴不能覆盖锁定字段')
  }
}

function pasteCellStyle(grid: DocumentTableGrid, owner: DocumentTableGridCell): DocumentCell['style'] {
  const style = cloneModel(owner.cell.style)
  delete style.marginSides
  return { ...style, fill: documentTableCellFill(grid.table, owner.cell),
    margin: documentTableCellMargin(grid.table, owner.cell, owner.row), borders: documentTableCellBorders(grid, owner) }
}

function pasteDestinationStyle(cell: DocumentCell): DocumentPasteDestinationStyle {
  const paragraph = allBlocks(documentTableCellBlocks(cell)).find(isDocumentTextBlock)
    ?? createParagraph()
  const { id: _id, text: _text, ...textStyle } = (paragraph.runs[0] as DocumentRun | undefined) ?? createRun()
  return { paragraphStyle: { ...paragraph.style }, textStyle }
}

/**
 * A rich table occupies its source rectangle at the logical selection origin.
 * Ordinary blocks replace the first selected cell's complete content container.
 * The existing table dimensions and column types remain the destination's state.
 */
export function prepareDocumentTablePasteMutation(before: DocumentModel, selection: DocumentSelection,
  sourceBlocks: readonly DocumentBlock[], context: DocumentPermissionContext, mode: 'source' | 'destination' = 'source'): DocumentTableMutationPlan {
  if (!selection.tableSelection) throw new RangeError('表格粘贴需要结构选区')
  if (mode !== 'source' && mode !== 'destination') throw new TypeError('表格粘贴格式模式无效')
  if (!Array.isArray(sourceBlocks) || sourceBlocks.some(block => !block || !block.metadata || !block.style || !Array.isArray(block.runs))) throw new TypeError('表格富文本粘贴必须包含规范化的文档块')
  const view = resolveDocumentTableViewSelection(before, selection.tableSelection)
  const block = findDocumentBlock(before, view.tableId)!, table = tableForBlock(block)!, grid = documentTableGrid(table)
  const sourceTable = sourceBlocks.length === 1 ? tableForBlock(sourceBlocks[0]!) : undefined
  const sourceGrid = sourceTable && documentTableGrid(sourceTable)
  if (!sourceBlocks.length) return { model: before, selection, changed: false }
  const first = grid.cellAt(view.range.startRow, view.range.startColumn)!
  const singleCell = !sourceGrid || sourceGrid.rowCount === 1 && sourceGrid.columnCount === 1
  const range: DocumentTableCellRange = singleCell
    ? { startRow: first.row, endRow: first.row + first.rowSpan - 1, startColumn: first.column, endColumn: first.column + first.colSpan - 1 }
    : { startRow: view.range.startRow, endRow: view.range.startRow + sourceGrid.rowCount - 1,
      startColumn: view.range.startColumn, endColumn: view.range.startColumn + sourceGrid.columnCount - 1 }
  if (range.endRow >= grid.rowCount || range.endColumn >= grid.columnCount) throw new RangeError('粘贴数据超过现有表格，请先插入足够的行列')
  const expanded = expandDocumentTableRange(grid, range)
  if (expanded.startRow !== range.startRow || expanded.endRow !== range.endRow
    || expanded.startColumn !== range.startColumn || expanded.endColumn !== range.endColumn) {
    throw new RangeError('富文本粘贴范围不能切开已有合并单元格，请先取消合并')
  }
  const targets = documentTableCellsInRange(grid, range)
  const permissionTargets = [view.tableId, ...targets.flatMap(owner => allBlocks(documentTableCellBlocks(owner.cell)).map(child => child.id))]
    .flatMap(id => permissionTargetsForBlock(before, id))
  assertDocumentPermission(before.permissionRules ?? [], context, 'edit', permissionTargets)
  for (const owner of targets) assertCellContentReplaceEditable(before, owner)

  const model = cloneModel(before)
  const copies = copyDocumentBlocksForPaste(sourceBlocks,{source:before,destination:model,permission:context}), incomingTable = sourceGrid ? tableForBlock(copies[0]!)! : undefined
  const pastedBookmarks = takeDocumentPasteBookmarks(copies)
  const incomingGrid = incomingTable && documentTableGrid(incomingTable)
  const destinationBlock = findDocumentBlock(model, view.tableId)!
  const destinationTable = tableForBlock(destinationBlock)!, destinationGrid = documentTableGrid(destinationTable)
  if (singleCell) {
    const owner = destinationGrid.cellAt(first.row, first.column)!
    owner.cell.blocks = incomingGrid ? documentTableCellBlocks(incomingGrid.anchors[0]!.cell) : copies
    delete owner.cell.style.nativeContinuationContent
    const parts = documentTableAppearanceSlots(destinationGrid, owner)
    // Replacing one complete content container invalidates its old paragraph IDs.
    // Preserve hidden styles but never recover the overwritten paragraphs.
    parts?.forEach((part, index) => {
      part.blockIds = index ? [] : owner.cell.blocks.map(block => block.id)
      delete part.selectedDropdownOptionId
      if (index) part.inserted = true
      else delete part.inserted
    })
    if (mode === 'destination') applyDocumentPasteDestinationStyle(owner.cell.blocks, pasteDestinationStyle(first.cell))
    if (incomingGrid && mode === 'source') {
      const style = pasteCellStyle(incomingGrid, incomingGrid.anchors[0]!)
      // The destination's vertical merge still owns its physical continuation properties.
      delete style.nativeContinuations
      delete style.nativeContinuationContent
      delete owner.cell.style.marginSides
      owner.cell.style = { ...owner.cell.style, ...style, verticalAlign: style.verticalAlign ?? 'top' }
      copyDocumentCellTextProperties(owner.cell.style, style)
      parts?.forEach((part, index) => {
        const previous = part.appearance!, borders = { ...previous.borders }
        if (index === 0) part.appearance = documentTableSlotAppearance(owner.cell.style)
        for (const side of DOCUMENT_TABLE_BORDER_SIDES) {
          const outer = side === 'top' ? index < owner.colSpan : side === 'bottom' ? index >= parts.length - owner.colSpan
            : side === 'left' ? index % owner.colSpan === 0 : index % owner.colSpan === owner.colSpan - 1
          const border = style.borders?.[side]
          if (outer && border) borders[side] = { ...border }
        }
        part.appearance!.borders = borders
      })
    }
    delete owner.cell.style.selectedDropdownOptionId
  } else {
    const replacedIds = new Set(documentTableCellsInRange(destinationGrid, range).map(owner => owner.cell.id))
    const rowIds = new Map(incomingTable!.rows.map((row, index) => [row.id, destinationTable.rows[range.startRow + index]!.id]))
    const incoming = incomingGrid!.anchors.map(owner => {
      const row = range.startRow + owner.row, column = range.startColumn + owner.column
      const previous = destinationGrid.cellAt(row, column)!, previousOwnerId = owner.cell.id
      if (mode === 'source') materializeDocumentTablePasteSlots(incomingGrid!, owner)
      owner.cell.style = pasteCellStyle(incomingGrid!, owner)
      if (mode === 'destination') {
        const right = destinationGrid.cellAt(row, column + owner.colSpan - 1)!, bottom = destinationGrid.cellAt(row + owner.rowSpan - 1, column)!
        delete owner.cell.style.marginSides
        owner.cell.style = { ...owner.cell.style, fill: documentTableCellFill(destinationTable, previous.cell),
          margin: documentTableCellMargin(destinationTable, previous.cell, row), verticalAlign: previous.cell.style.verticalAlign ?? 'top',
          borders: { top: documentTableCellBorder(destinationGrid, previous, 'top'), left: documentTableCellBorder(destinationGrid, previous, 'left'),
            right: documentTableCellBorder(destinationGrid, right, 'right'), bottom: documentTableCellBorder(destinationGrid, bottom, 'bottom') } }
        const previousIndex = (row - previous.row) * previous.colSpan + column - previous.column
        const originalAppearance = documentTableAppearanceSlots(destinationGrid, previous)?.[previousIndex]?.appearance
        copyDocumentCellTextProperties(owner.cell.style, originalAppearance ?? previous.cell.style)
        const slots = documentTableAppearanceSlots(incomingGrid!, owner)
        slots?.forEach((part, index) => {
          const targetRow = row + Math.floor(index / owner.colSpan), targetColumn = column + index % owner.colSpan
          const target = destinationGrid.cellAt(targetRow, targetColumn)!
          const targetIndex = (targetRow - target.row) * target.colSpan + targetColumn - target.column
          const destination = documentTableAppearanceSlots(destinationGrid, target)?.[targetIndex]
          part.appearance = documentTableSlotAppearance(destination?.appearance ?? target.cell.style)
          part.width = destination?.width ? copyDocumentTableSlotWidth(destination.width) : documentTableSlotWidth(destinationGrid, targetColumn, target.cell)
        })
        const destinationStyle = pasteDestinationStyle(previous.cell)
        for (const content of documentTableCellContentContainers(owner.cell)) applyDocumentPasteDestinationStyle(content, destinationStyle)
      }
      // Preserve an existing anchor identity; split children get their new paste IDs.
      if (previous.row === row && previous.column === column) owner.cell.id = previous.cell.id
      owner.cell.columnIndex = column
      delete owner.cell.style.selectedDropdownOptionId
      const origin = owner.cell.mergeOrigin
      if (origin) {
        origin.rows = origin.rows.map(id => rowIds.get(id)!)
        origin.cells[0]!.id = owner.cell.id
      }
      rebindDocumentTableContinuations(destinationTable, owner.cell, row, previousOwnerId, rowIds)
      return { cell: owner.cell, row, column, rowSpan: owner.rowSpan, colSpan: owner.colSpan }
    })
    rebuild(destinationTable, [...placements(destinationGrid).filter(owner => !replacedIds.has(owner.cell.id)), ...incoming])
  }
  const afterGrid = documentTableGrid(destinationTable)
  if (incomingGrid) {
    const slots = documentTableFormatSlots(afterGrid, documentTableCellsInRange(afterGrid, range), range)
    const borders = slots.cells.flatMap(owner => DOCUMENT_TABLE_BORDER_SIDES.flatMap(side => {
      const neighbours = [...sharedBorderNeighbours(slots, owner, side)]
      // Internal pasted edges belong to the source cells, including the hidden ones.
      if (!neighbours.some(other => other.row < range.startRow || other.column < range.startColumn
        || other.row >= range.endRow + 1 || other.column >= range.endColumn + 1)) return []
      return [{ owner, side, border: documentTableCellBorder(afterGrid, owner, side) }]
    }))
    for (const { owner, side, border } of borders) setSharedBorder(slots, owner, side, border)
    slots.publish()
  }
  if (!textTargets(model).length) afterGrid.cellAt(range.startRow, range.startColumn)!.cell.blocks.push(createParagraph())
  const next = createDocumentTableViewSelection(model, view.tableId, range, singleCell ? 'cell' : 'range', undefined, selection)
  reconcileDocumentContentControlTableRows(before, model)
  reconcileDocumentContentControlBlockEdits(before, model, { selection, absorbAdjacentInsertions: false })
  reconcileDocumentTableAnchors(before, model, collapsedSelection(next.anchor))
  reconcileDocumentEmbeddedEdits(before, model)
  publishDocumentPasteBookmarks(model, pastedBookmarks)
  for (const ancestor of documentBlockAncestry(model, view.tableId) ?? []) delete ancestor.metadata.html
  const previousCells = new Map(grid.anchors.map(owner => [owner.cell.id, owner.cell]))
  const changedCellTargets = afterGrid.anchors.flatMap(owner => JSON.stringify(previousCells.get(owner.cell.id)?.style) !== JSON.stringify(owner.cell.style)
    ? allBlocks(documentTableCellBlocks(owner.cell)).flatMap(child => [...permissionTargetsForBlock(before, child.id), ...permissionTargetsForBlock(model, child.id)]) : [])
  assertDocumentPermission(before.permissionRules ?? [], context, 'edit', [
    ...permissionTargetsForChangedBlocks(before, model), ...changedCellTargets,
    ...[view.tableId, ...[...documentTableCellsInRange(afterGrid, range)].flatMap(owner => allBlocks(documentTableCellBlocks(owner.cell)).map(child => child.id))]
      .flatMap(id => permissionTargetsForBlock(model, id)),
  ])
  documentTableGrid(destinationTable)
  validateDocumentContentControlRanges(model)
  documentTextFieldRanges(model)
  return { model, selection: next, changed: JSON.stringify(before) !== JSON.stringify(model) }
}
