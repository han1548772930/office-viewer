import { documentTableSplitContents } from './document-table-merge-origin'
import type { DocumentBlock, DocumentModel } from '../../../domain/model'
import {
  clampPoint, collapsedSelection, findDocumentBlock, runText, runsForTarget, tableForBlock, textTargets,
  type DocumentSelection, type DocumentTableViewSelection, type TextTarget,
} from './document-model'
import {
  assertDocumentTableRange, documentTableCellsInRange, documentTableGrid, documentTableWholeRange, expandDocumentTableRange,
  type DocumentTableCellRange, type DocumentTableGrid,
} from './document-table-grid'
import { documentTableCellBlocks } from './document-table-continuations'
import { documentBlockChildContainers } from './document-structural-blocks'

export function cloneDocumentSelection(selection: DocumentSelection): DocumentSelection {
  return { anchor: { ...selection.anchor }, focus: { ...selection.focus },
    ...(selection.tableSelection ? { tableSelection: { ...selection.tableSelection, range: { ...selection.tableSelection.range } } } : {}) }
}

export function sameDocumentTableViewSelection(left?: DocumentTableViewSelection, right?: DocumentTableViewSelection): boolean {
  if (!left || !right) return left === right
  return left.tableId === right.tableId && left.kind === right.kind && left.pageAffinity === right.pageAffinity
    && left.range.startRow === right.range.startRow && left.range.endRow === right.range.endRow
    && left.range.startColumn === right.range.startColumn && left.range.endColumn === right.range.endColumn
}

export function assertDocumentTableViewSelectionShape(view: DocumentTableViewSelection): void {
  if (!view || typeof view !== 'object' || typeof view.tableId !== 'string' || !view.tableId.trim()
    || !['table', 'row', 'column', 'cell', 'range'].includes(view.kind) || !view.range || typeof view.range !== 'object'
    || ![view.range.startRow, view.range.endRow, view.range.startColumn, view.range.endColumn].every(value => Number.isSafeInteger(value) && value >= 0)
    || view.range.endRow < view.range.startRow || view.range.endColumn < view.range.startColumn
    || view.pageAffinity !== undefined && (!Number.isSafeInteger(view.pageAffinity) || view.pageAffinity < 0)) throw new TypeError('表格结构选区无效')
}

/** A header addresses logical slots. The intersecting owners still supply text and permissions. */
export function documentTableViewRange(grid: DocumentTableGrid, view: DocumentTableViewSelection): DocumentTableCellRange {
  assertDocumentTableRange(grid, view.range)
  return view.kind === 'row' || view.kind === 'column' ? { ...view.range } : expandDocumentTableRange(grid, view.range)
}

/** Resolve the selection kind after merging the touched cells. An explicit
 * header on a one-row/column table remains a header. */
function resolvedTableKind(grid: DocumentTableGrid, range: DocumentTableCellRange,
  requested: DocumentTableViewSelection['kind']): DocumentTableViewSelection['kind'] {
  const single = range.startRow === range.endRow && range.startColumn === range.endColumn
  if (requested === 'cell') {
    const owner = grid.cellAt(range.startRow, range.startColumn)!
    if (single || owner.row === range.startRow && owner.column === range.startColumn
      && owner.row + owner.rowSpan - 1 === range.endRow && owner.column + owner.colSpan - 1 === range.endColumn) return 'cell'
  }
  const rows = range.startColumn === 0 && range.endColumn === grid.columnCount - 1
  const columns = range.startRow === 0 && range.endRow === grid.rowCount - 1
  if (requested === 'row' && rows || requested === 'column' && columns) return requested
  return rows && columns ? 'table' : single ? 'cell' : 'range'
}

export function resolveDocumentTableViewSelection(model: DocumentModel, view: DocumentTableViewSelection): DocumentTableViewSelection {
  assertDocumentTableViewSelectionShape(view)
  const block = findDocumentBlock(model, view.tableId), table = block && tableForBlock(block)
  if (!table) throw new RangeError('表格结构选区已不存在')
  const grid = documentTableGrid(table)
  const range = documentTableViewRange(grid, view)
  const kind = resolvedTableKind(grid, range, view.kind)
  // A partial axis request loses header semantics. Expand it before returning
  // so resolving the resulting selection a second time retains the same bounds.
  if ((view.kind === 'row' || view.kind === 'column') && kind !== view.kind) {
    const expanded = expandDocumentTableRange(grid, range)
    return { ...view, range: expanded, kind: resolvedTableKind(grid, expanded, kind) }
  }
  return { ...view, range, kind }
}

export function documentTableDescendantIds(blocks: readonly DocumentBlock[]): Set<string> {
  const ids = new Set<string>()
  const visit = (items: readonly DocumentBlock[]) => {
    for (const block of items) {
      ids.add(block.id)
      for (const content of documentBlockChildContainers(block)) visit(content)
    }
  }
  visit(blocks)
  return ids
}

/** Project only selected slots of a local merge. Unpartitioned owners keep the
 * complete permission boundary, including continuations and inline objects. */
export function documentTableSelectedBlockIds(grid: DocumentTableGrid, range: DocumentTableCellRange, scope?: 'top-left'): Set<string> {
  const owners = scope === 'top-left' ? [grid.cellAt(range.startRow, range.startColumn)!] : documentTableCellsInRange(grid, range)
  const blocks: DocumentBlock[] = []
  let occupied: Set<string> | undefined
  for (const owner of owners) {
    const partial = owner.row < range.startRow || owner.column < range.startColumn
      || owner.row + owner.rowSpan - 1 > range.endRow || owner.column + owner.colSpan - 1 > range.endColumn
    const parts = partial && owner.cell.mergeOrigin && documentTableSplitContents(grid, owner,
      occupied ??= new Set(grid.anchors.map(item => item.cell.id)))
    if (!parts) {
      for (const block of documentTableCellBlocks(owner.cell)) blocks.push(block)
      continue
    }
    parts.forEach((part, index) => {
      const row = owner.row + Math.floor(index / owner.colSpan), column = owner.column + index % owner.colSpan
      if (row < range.startRow || row > range.endRow || column < range.startColumn || column > range.endColumn) return
      for (const block of part.blocks) blocks.push(block)
    })
  }
  return documentTableDescendantIds(blocks)
}

/** Selects actual paragraphs in the logical range, including nested cell text. */
export function documentTableSelectedTextTargets(model: DocumentModel, view: DocumentTableViewSelection, scope?: 'top-left'): TextTarget[] {
  const normalized = resolveDocumentTableViewSelection(model, view), block = findDocumentBlock(model, normalized.tableId)!
  const ids = documentTableSelectedBlockIds(documentTableGrid(tableForBlock(block)!), normalized.range, scope)
  return textTargets(model).filter(target => ids.has(target.cellBlockId ?? target.blockId))
}

/** Read/select never manufactures paragraphs in an object-only cell. */
export function createDocumentTableViewSelection(model: DocumentModel, tableId: string, range: DocumentTableCellRange,
  kind: DocumentTableViewSelection['kind'] = 'range', pageAffinity?: number, fallback?: DocumentSelection): DocumentSelection {
  const view = resolveDocumentTableViewSelection(model, { tableId, range, kind, ...(pageAffinity === undefined ? {} : { pageAffinity }) })
  const targets = documentTableSelectedTextTargets(model, view), first = targets[0], last = targets.at(-1)
  let selection: DocumentSelection
  if (first && last) selection = { anchor: { ...first, offset: 0, ...(pageAffinity === undefined ? {} : { pageAffinity }) },
    focus: { ...last, offset: runText(runsForTarget(model, last)).length, ...(pageAffinity === undefined ? {} : { pageAffinity }) } }
  else if (fallback) selection = { anchor: clampPoint(model, fallback.anchor), focus: clampPoint(model, fallback.focus) }
  else {
    const target = textTargets(model)[0]
    if (!target) throw new RangeError('文档没有合法的输入定位点')
    selection = collapsedSelection({ ...target, offset: 0 })
  }
  return { ...selection, tableSelection: view }
}

/** A completely deleted interval collapses to the following slot, or to the
 * last surviving slot when removal reaches the end of the grid. */
export function documentTableSelectionAfterDeletion(view: DocumentTableViewSelection, axis: 'row' | 'column',
  removed: DocumentTableCellRange, grid: DocumentTableGrid): DocumentTableCellRange {
  const row = axis === 'row', start = row ? 'startRow' : 'startColumn', end = row ? 'endRow' : 'endColumn'
  const last = (row ? grid.rowCount : grid.columnCount) - 1
  const lower = removed[start], upper = removed[end], count = upper - lower + 1
  const firstSlot = view.range[start], lastSlot = view.range[end]
  const firstSurvivor = firstSlot < lower ? firstSlot : firstSlot > upper ? firstSlot - count : lower
  const lastSurvivor = lastSlot < lower ? lastSlot : lastSlot > upper ? lastSlot - count : lower - 1
  const range = { ...view.range }
  range[start] = Math.min(firstSurvivor, last)
  range[end] = Math.min(Math.max(firstSurvivor, lastSurvivor), last)
  return documentTableViewRange(grid, { ...view, range })
}

/** Rows have IDs. Columns use the mutation’s slot mapping, including slots covered by merged cells. */
export function rebaseDocumentTableViewSelection(before: DocumentModel, after: DocumentModel,
  view?: DocumentTableViewSelection, clearPageAffinity = false, mapColumn?: (column: number) => number | undefined): DocumentTableViewSelection | undefined {
  if (!view) return undefined
  const source = findDocumentBlock(before, view.tableId), destination = findDocumentBlock(after, view.tableId)
  const first = source && tableForBlock(source), last = destination && tableForBlock(destination)
  if (!first || !last) return undefined
  const sourceGrid = documentTableGrid(first), nextGrid = documentTableGrid(last)
  assertDocumentTableRange(sourceGrid, view.range)
  const { pageAffinity, ...identity } = view
  const retained = clearPageAffinity || pageAffinity === undefined ? identity : view
  if (view.kind === 'row' && view.range.startColumn === 0 && view.range.endColumn === sourceGrid.columnCount - 1) {
    const ids = new Set(first.rows.slice(view.range.startRow, view.range.endRow + 1).map(row => row.id))
    const startRow = last.rows.findIndex(row => ids.has(row.id))
    if (startRow < 0) return undefined
    let endRow = last.rows.length - 1
    while (endRow > startRow && !ids.has(last.rows[endRow]!.id)) endRow--
    return { ...retained, range: { ...documentTableWholeRange(nextGrid), startRow, endRow } }
  }
  if (view.kind === 'column' && view.range.startRow === 0 && view.range.endRow === sourceGrid.rowCount - 1
    && (mapColumn || sourceGrid.columnCount === nextGrid.columnCount)) {
    let startColumn = nextGrid.columnCount, endColumn = -1
    for (let column = view.range.startColumn; column <= view.range.endColumn; column++) {
      const mapped = mapColumn ? mapColumn(column) : column
      if (mapped === undefined || mapped < 0 || mapped >= nextGrid.columnCount) continue
      startColumn = Math.min(startColumn, mapped)
      endColumn = Math.max(endColumn, mapped)
    }
    if (endColumn < 0) return undefined
    return { ...retained, range: { ...documentTableWholeRange(nextGrid), startColumn, endColumn } }
  }
  const selectedIds = new Set(documentTableCellsInRange(sourceGrid, documentTableViewRange(sourceGrid, view)).map(owner => owner.cell.id))
  const survivors = nextGrid.anchors.filter(owner => selectedIds.has(owner.cell.id))
  if (!survivors.length) return undefined
  const range = view.kind === 'table' ? documentTableWholeRange(nextGrid) : survivors.reduce((range, owner) => ({
    startRow: Math.min(range.startRow, owner.row), endRow: Math.max(range.endRow, owner.row + owner.rowSpan - 1),
    startColumn: Math.min(range.startColumn, owner.column), endColumn: Math.max(range.endColumn, owner.column + owner.colSpan - 1),
  }), { startRow: nextGrid.rowCount - 1, endRow: 0, startColumn: nextGrid.columnCount - 1, endColumn: 0 })
  return { ...retained, range: documentTableViewRange(nextGrid, { ...view, range }) }
}
