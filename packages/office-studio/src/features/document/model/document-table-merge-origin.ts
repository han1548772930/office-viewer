import { createParagraph, documentId, isDocumentCellTextDirection, type DocumentCell } from './document-model'
import { documentTableCellBorders, documentTableCellFill, documentTableCellMargin } from './document-table-style'
import type { DocumentTableCellRange, DocumentTableGrid, DocumentTableGridCell } from './document-table-grid'

type Slot = NonNullable<DocumentCell['mergeOrigin']>['cells'][number]
type Appearance = NonNullable<Slot['appearance']>

/** Replace the entire direct text property set. A missing property on the
 * destination must clear a source override, including an explicit false. */
export function copyDocumentCellTextProperties(target: Appearance, source: Appearance): void {
  if (isDocumentCellTextDirection(source.textDirection)) target.textDirection = source.textDirection
  else delete target.textDirection
  for (const key of ['tcHideMark', 'tcFitText', 'noWrap'] as const) {
    const flag = source[key]
    if (typeof flag === 'boolean') target[key] = flag
    else delete target[key]
  }
}

/** Keep only editable visual properties. Native continuations and typed values
 * have their own identities and must never be replayed from a style snapshot. */
export function documentTableSlotAppearance(style: Appearance): Appearance {
  const result: Appearance = {}
  copyDocumentCellTextProperties(result, style)
  if (style.fill !== undefined) result.fill = style.fill
  if (style.background !== undefined) result.background = style.background
  if (style.verticalAlign !== undefined) result.verticalAlign = style.verticalAlign
  if (style.margin) result.margin = { ...style.margin }
  if (style.marginSides) result.marginSides = [...style.marginSides]
  if (style.borders) {
    result.borders = {}
    for (const side of ['top', 'right', 'bottom', 'left'] as const) {
      const border = style.borders[side]
      if (border) result.borders[side] = { ...border }
    }
  }
  return result
}

export function restoreDocumentTableAppearance(cell: DocumentCell, appearance: Appearance): void {
  for (const key of ['textDirection', 'tcHideMark', 'tcFitText', 'noWrap', 'fill', 'background', 'verticalAlign', 'margin', 'marginSides', 'borders'] as const) delete cell.style[key]
  Object.assign(cell.style, documentTableSlotAppearance(appearance))
}

/** The compact owner displays the first slot with the far right and bottom edges. */
export function projectDocumentTableAppearance(cell: DocumentCell): void {
  const origin = cell.mergeOrigin, first = origin?.cells[0]?.appearance
  if (!origin || !first) return
  restoreDocumentTableAppearance(cell, first)
  for (const side of ['right', 'bottom'] as const) {
    const index = side === 'right' ? origin.columns - 1 : origin.cells.length - origin.columns
    const border = origin.cells[index]?.appearance?.borders?.[side]
    if (border) (cell.style.borders ??= {})[side] = { ...border }
    else if (cell.style.borders) delete cell.style.borders[side]
  }
}

/** Visual slots are independent of paragraph edits and never supply text. */
export function documentTableAppearanceSlots(grid: DocumentTableGrid, owner: DocumentTableGridCell) {
  const { cell, colSpan, rowSpan, row } = owner, origin = cell.mergeOrigin
  if (origin?.version !== 1 || origin.columns !== colSpan || !Array.isArray(origin.rows) || origin.rows.length !== rowSpan
    || !Array.isArray(origin.cells) || origin.cells.length !== colSpan * rowSpan || origin.cells[0]?.id !== cell.id
    || cell.style.nativeContinuationContent || cell.style.nativeContinuations
    || !origin.rows.every((id, offset) => grid.table.rows[row + offset]?.id === id)
    || !origin.cells.every(part => part?.appearance && typeof part.appearance === 'object')) return
  return origin.cells
}

/** Materialize the selected physical slots for formatting. Their style objects
 * point to the live slot appearances. The compact grid itself stays intact. */
export function documentTableFormatSlots(grid: DocumentTableGrid, owners: readonly DocumentTableGridCell[],
  range: DocumentTableCellRange, withBlocks = false) {
  const expanded = new Map<DocumentTableGridCell, DocumentTableGridCell[] | null>()
  let occupied: Set<string> | undefined
  function slots(owner: DocumentTableGridCell) {
    if (!owner.cell.mergeOrigin) return null
    if (expanded.has(owner)) return expanded.get(owner)!
    const parts = documentTableAppearanceSlots(grid, owner)
    const contents = parts && withBlocks && documentTableSplitContents(grid, owner,
      occupied ??= new Set(grid.anchors.map(item => item.cell.id)))
    const result = parts?.map((part, index) => {
      const row = owner.row + Math.floor(index / owner.colSpan), column = owner.column + index % owner.colSpan
      const cell: DocumentCell = { id: part.id, style: part.appearance!, columnIndex: column, rowSpan: 1, colSpan: 1,
        blocks: contents ? contents[index]!.blocks : owner.cell.blocks }
      return { ...owner, row, column, cell, rowSpan: 1, colSpan: 1 }
    }) ?? null
    expanded.set(owner, result)
    return result
  }
  const cells = owners.flatMap(owner => slots(owner)?.filter(slot => slot.row >= range.startRow && slot.row <= range.endRow
    && slot.column >= range.startColumn && slot.column <= range.endColumn) ?? [owner])
  function cellAt(row: number, column: number) {
    const owner = grid.cellAt(row, column)
    if (!owner) return
    return slots(owner)?.[(row - owner.row) * owner.colSpan + column - owner.column] ?? owner
  }
  function publish() {
    for (const [owner, parts] of expanded) if (parts) projectDocumentTableAppearance(owner.cell)
  }
  return { cells, cellAt, publish }
}

/** Freeze inherited values before the clipboard rectangle changes the outside
 * edges or the target supplies different table defaults. Only use on a copy. */
export function materializeDocumentTablePasteSlots(grid: DocumentTableGrid, owner: DocumentTableGridCell): void {
  const parts = documentTableAppearanceSlots(grid, owner)
  if (!parts) return
  for (const [index, part] of parts.entries()) {
    const row = owner.row + Math.floor(index / owner.colSpan), column = owner.column + index % owner.colSpan
    const style = part.appearance!
    const cell: DocumentCell = { id: part.id, blocks: [], style, columnIndex: column, rowSpan: 1, colSpan: 1 }
    style.margin = documentTableCellMargin(grid.table, cell, row)
    delete style.marginSides
    style.fill = documentTableCellFill(grid.table, cell)
    style.borders = documentTableCellBorders(grid, { ...owner, row, column, cell, rowSpan: 1, colSpan: 1 })
  }
}

export function documentTableSlotWidth(grid: DocumentTableGrid, column: number, cell: DocumentCell): NonNullable<Slot['width']> {
  const px = grid.table.columnWidths?.[column]
  return { preferred: cell.style.preferredWidth ? { ...cell.style.preferredWidth } : null,
    gridTwips: px === undefined ? null : Math.round(px * 15) }
}

export function copyDocumentTableSlotWidth(saved: NonNullable<Slot['width']>): NonNullable<Slot['width']> {
  const { preferred, gridTwips } = saved
  if (gridTwips !== null && (!Number.isSafeInteger(gridTwips) || gridTwips < 0)) throw new RangeError('表格原格网格宽度无效')
  if (preferred === null) return { preferred, gridTwips }
  if (preferred?.type === 'auto' || preferred?.type === 'nil') return { preferred: { type: preferred.type }, gridTwips }
  if ((preferred?.type === 'pct' || preferred?.type === 'dxa') && Number.isFinite(preferred.value) && preferred.value >= 0) {
    return { preferred: { type: preferred.type, value: preferred.value }, gridTwips }
  }
  throw new RangeError('表格原格首选宽度无效')
}

/** Preserve the original unit unless this column was actually resized. */
export function restoreDocumentTableSlotWidth(cell: DocumentCell, saved: NonNullable<Slot['width']>, px: number | undefined): void {
  const { preferred, gridTwips } = copyDocumentTableSlotWidth(saved)
  if (!preferred) delete cell.style.preferredWidth
  else if (px !== undefined && Math.round(px * 15) !== gridTwips) cell.style.preferredWidth = { type: 'dxa', value: Math.round(px * 15) }
  else cell.style.preferredWidth = preferred
}

/** The compact grid removes covered cells. Keep identities in row-major order. */
export function documentTableMergeOrigin(grid: DocumentTableGrid, range: DocumentTableCellRange,
  owners: readonly DocumentTableGridCell[]): NonNullable<DocumentCell['mergeOrigin']> {
  return { version: 1, columns: range.endColumn - range.startColumn + 1,
    rows: grid.table.rows.slice(range.startRow, range.endRow + 1).map(row => row.id),
    cells: owners.map(({ cell, column }) => ({ id: cell.id, width: documentTableSlotWidth(grid, column, cell), blockIds: cell.blocks.map(block => block.id),
      ...(cell.style.selectedDropdownOptionId !== undefined ? { selectedDropdownOptionId: cell.style.selectedDropdownOptionId } : {}),
      appearance: documentTableSlotAppearance(cell.style) })) }
}

/** Split live paragraphs only when every identity still matches. A reordered or
 * replaced document keeps all current blocks on its owner, with no stale replay. */
export function documentTableSplitContents(grid: DocumentTableGrid, owner: DocumentTableGridCell, occupied?: ReadonlySet<string>) {
  const { cell, row, rowSpan, colSpan } = owner, origin = cell.mergeOrigin
  if (origin?.version !== 1 || origin.columns !== colSpan || !Array.isArray(origin.rows) || origin.rows.length !== rowSpan
    || !Array.isArray(origin.cells) || origin.cells.length !== rowSpan * colSpan || origin.cells[0]?.id !== cell.id
    || cell.style.nativeContinuationContent || cell.style.nativeContinuations) return
  for (let index = 0; index < rowSpan; index++) {
    if (origin.rows[index] !== grid.table.rows[row + index]?.id) return
  }
  const live = occupied ?? new Set(grid.anchors.map(item => item.cell.id))
  const reserved = new Set<string>()
  const contents: Array<Pick<DocumentCell, 'id' | 'blocks'>> = []
  let cursor = 0
  for (const part of origin.cells) {
    if (!part || typeof part.id !== 'string' || !part.id || reserved.has(part.id)
      || part.id !== cell.id && live.has(part.id) || !Array.isArray(part.blockIds)
      || cursor + part.blockIds.length > cell.blocks.length) return
    reserved.add(part.id)
    const start = cursor
    for (const id of part.blockIds) {
      if (typeof id !== 'string' || !id || id !== cell.blocks[cursor++]?.id) return
    }
    contents.push({ id: part.id, blocks: cell.blocks.slice(start, cursor) })
  }
  return cursor === cell.blocks.length ? contents : undefined
}

export function documentTableMergeSlotRemoved(owner: DocumentTableGridCell, index: number,
  axis: 'row' | 'column', start: number, end: number): boolean {
  const slot = axis === 'row' ? owner.row + Math.floor(index / owner.colSpan) : owner.column + index % owner.colSpan
  return slot >= start && slot <= end
}

/** A local merge has one live block array, but its surviving slots must keep
 * their own contents when an axis is removed. Native continuations have their
 * own row deletion rules and never enter this path. */
export function documentTableTrimMerge(grid: DocumentTableGrid, owner: DocumentTableGridCell, axis: 'row' | 'column',
  start: number, end: number, occupied: Set<string>): boolean {
  const { cell, colSpan } = owner, origin = cell.mergeOrigin
  if (!origin || cell.style.nativeContinuationContent || cell.style.nativeContinuations) return false
  const contents = documentTableSplitContents(grid, owner, occupied)
  if (!contents) {
    // Once paragraph boundaries change there is no safe partition. Preserve
    // the current paragraphs on the surviving owner.
    delete cell.mergeOrigin
    return true
  }
  const keep = (index: number) => !documentTableMergeSlotRemoved(owner, index, axis, start, end)
  const cells = origin.cells.filter((_, index) => keep(index))
  const first = cells[0]
  if (!first) return false
  const rows = origin.rows.filter((_, index) => axis !== 'row' || keep(index * colSpan))
  cell.id = first.id
  occupied.add(first.id)
  const selected = first.selectedDropdownOptionId
  const sourceIndex = origin.cells.indexOf(first), config = grid.table.columnTypes?.[owner.column + sourceIndex % colSpan]
  if (selected !== undefined && config?.type === 'dropdown' && contents[sourceIndex]?.blocks.length === 1
    && config.dropdownOptions?.some(option => option.id === selected && option.label === contents[sourceIndex]!.blocks[0]!.runs.map(run => run.text).join(''))) {
    cell.style.selectedDropdownOptionId = selected
  } else delete cell.style.selectedDropdownOptionId
  cell.blocks = contents.flatMap((part, index) => keep(index) ? part.blocks : [])
  if (cells.length === 1) {
    if (first.appearance) restoreDocumentTableAppearance(cell, first.appearance)
    if (first.width) restoreDocumentTableSlotWidth(cell, first.width, grid.table.columnWidths?.[owner.column + sourceIndex % colSpan])
    if (first.inserted && !cell.blocks.length) cell.blocks = [createParagraph()]
    delete cell.mergeOrigin
  } else {
    cell.mergeOrigin = { version: 1, rows, columns: cells.length / rows.length, cells }
    projectDocumentTableAppearance(cell)
  }
  return true
}

/** Inserting inside a local merge creates covered slots with no visible text.
 * Their blank paragraphs are materialized only when the cells become independent. */
export function documentTableExtendMerge(cell: DocumentCell, axis: 'row' | 'column', offset: number,
  amount: number, insertedRows?: readonly string[]): void {
  const origin = cell.mergeOrigin
  if (!origin || origin.version !== 1 || origin.columns !== cell.colSpan || !Array.isArray(origin.rows)
    || origin.rows.length !== cell.rowSpan || !Array.isArray(origin.cells) || origin.cells.length !== cell.colSpan * cell.rowSpan
    || offset < 1 || offset >= (axis === 'row' ? cell.rowSpan : cell.colSpan)) return
  const rows = origin.rows.slice()
  if (axis === 'row') {
    if (insertedRows?.length !== amount) return
    rows.splice(offset, 0, ...insertedRows)
  }
  const columns = origin.columns + (axis === 'column' ? amount : 0)
  const cells: typeof origin.cells = []
  let cursor = 0
  for (let row = 0; row < rows.length; row++) for (let column = 0; column < columns; column++) {
    const slot = axis === 'row' ? row : column
    if (slot < offset || slot >= offset + amount) cells.push(origin.cells[cursor++]!)
    else {
      const source = cells[axis === 'row' ? (offset - 1) * columns + column : row * columns + offset - 1]
      const template = source?.appearance
      cells.push({ id: documentId('cell'), blockIds: [], inserted: true,
        ...(source?.width ? { width: copyDocumentTableSlotWidth(source.width) } : {}),
        ...(template ? { appearance: documentTableSlotAppearance(template) } : {}) })
    }
  }
  cell.mergeOrigin = { version: 1, rows, columns, cells }
}
