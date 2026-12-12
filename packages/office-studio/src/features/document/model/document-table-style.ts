import type {
  DocumentCell, DocumentTable, DocumentTableBorder, DocumentTableBorderSide, DocumentTableCellMargin,
  DocumentTableColumnTypeConfig,
} from './document-model'
import type { DocumentTableGrid, DocumentTableGridCell } from './document-table-grid'

export const DOCUMENT_TABLE_MIN_ROW_HEIGHT = 34
export const DOCUMENT_TABLE_DEFAULT_MARGIN: DocumentTableCellMargin = { top: 8, right: 8, bottom: 8, left: 8 }
export const DOCUMENT_TABLE_DEFAULT_BORDER: DocumentTableBorder = { width: 1, color: '#aab3bf', style: 'solid' }
export const DOCUMENT_TABLE_BORDER_SIDES: readonly DocumentTableBorderSide[] = ['top', 'right', 'bottom', 'left']
export type DocumentTableBorderPreset = 'all' | 'inner' | 'outer' | 'top' | 'bottom' | 'left' | 'right' | 'none' | 'innerHorizontal' | 'innerVertical'
export const DOCUMENT_TABLE_BORDER_PRESETS: readonly DocumentTableBorderPreset[] = ['all', 'inner', 'outer', 'top', 'bottom', 'left', 'right', 'none', 'innerHorizontal', 'innerVertical']

export function assertDocumentTableColor(color: string | null): void {
  if (color === null) return
  if (typeof color !== 'string' || !/^(?:#[\da-f]{3,4}|#[\da-f]{6}|#[\da-f]{8}|[a-z]+|(?:rgb|rgba|hsl|hsla)\([\d\s.,%+\-/]+\))$/i.test(color)) {
    throw new TypeError('表格颜色必须是有效的 CSS 颜色')
  }
}

export function assertDocumentTableMargin(margin: DocumentTableCellMargin): void {
  if (!margin || !DOCUMENT_TABLE_BORDER_SIDES.every(side => Number.isFinite(margin[side]) && margin[side] >= 0)) throw new RangeError('表格单元格边距必须是非负 CSS px')
}

export function assertDocumentTableBorder(border: DocumentTableBorder): void {
  if (!border || !Number.isFinite(border.width) || border.width < 0 || !['solid', 'dot', 'dash'].includes(border.style)) throw new RangeError('表格边框宽度或样式无效')
  assertDocumentTableColor(border.color)
}

export function assertDocumentTableBorderPatch(patch: Partial<DocumentTableBorder>): void {
  if (!patch || typeof patch !== 'object' || Array.isArray(patch) || Object.keys(patch).some(key => !['width', 'color', 'style'].includes(key))
    || !Object.values(patch).some(value => value !== undefined)) throw new TypeError('表格边框更改必须包含颜色、宽度或样式')
  assertDocumentTableBorder(documentTableBorderWithPatch(DOCUMENT_TABLE_DEFAULT_BORDER, patch))
}

/** Optional DTO fields have the same meaning whether omitted or explicitly undefined. */
export function documentTableBorderWithPatch(border: DocumentTableBorder, patch: Partial<DocumentTableBorder>): DocumentTableBorder {
  return {
    width: patch.width === undefined ? border.width : patch.width,
    color: patch.color === undefined ? border.color : patch.color,
    style: patch.style === undefined ? border.style : patch.style,
  }
}

export function assertDocumentTableMarginPatch(patch: Partial<DocumentTableCellMargin>): void {
  if (!patch || typeof patch !== 'object' || Array.isArray(patch) || Object.keys(patch).some(key => !(DOCUMENT_TABLE_BORDER_SIDES as readonly string[]).includes(key))
    || !Object.values(patch).some(value => value !== undefined)) throw new TypeError('表格边距更改必须包含至少一个方向')
  for (const side of DOCUMENT_TABLE_BORDER_SIDES) if (patch[side] !== undefined && (!Number.isFinite(patch[side]) || patch[side]! < 0)) throw new RangeError('表格单元格边距必须是非负 CSS px')
}

export interface DocumentTableCommonValue<T> { value: T | undefined; mixed: boolean }
export function documentTableCommonValue<T>(values: readonly T[]): DocumentTableCommonValue<T> {
  const value = values[0], mixed = values.length > 1 && values.some(candidate => !Object.is(candidate, value))
  return { value: mixed ? undefined : value, mixed }
}

export function documentTableCheckboxChecked(text: string): boolean {
  return /^(?:true|1|yes|checked)$/i.test(text.trim())
}

export function assertDocumentTableColumnType(config: DocumentTableColumnTypeConfig): void {
  if (!config || !['text', 'number', 'date', 'checkbox', 'dropdown'].includes(config.type)) throw new TypeError('表格列类型无效')
  if (config.dropdownOptions !== undefined) {
    if (!Array.isArray(config.dropdownOptions)) throw new TypeError('表格下拉选项必须是数组')
    const ids = new Set<string>()
    for (const option of config.dropdownOptions) {
      if (!option || typeof option.id !== 'string' || !option.id || ids.has(option.id) || typeof option.label !== 'string') throw new TypeError('表格下拉选项标识或标签无效')
      ids.add(option.id)
      if (option.color !== undefined) assertDocumentTableColor(option.color)
    }
  }
}

export function documentTableCellMargin(table: DocumentTable, cell?: DocumentCell, row?: number): DocumentTableCellMargin {
  const base = { ...(table.style?.cellMargin ?? DOCUMENT_TABLE_DEFAULT_MARGIN) }
  const defaults = row === undefined ? undefined : table.rows[row]?.cellMargin
  if (defaults) for (const side of DOCUMENT_TABLE_BORDER_SIDES) {
    const value = defaults[side]
    if (value !== undefined) base[side] = value
  }
  const margin = cell?.style.margin, direct = cell?.style.marginSides
  assertDocumentTableMargin(base)
  if (!margin) return base
  assertDocumentTableMargin(margin)
  if (!direct) return { ...margin }
  for (const side of direct) base[side] = margin[side]
  return base
}

export function documentTableCellFill(table: DocumentTable, cell: DocumentCell): string {
  const fill = cell.style.fill ?? cell.style.background ?? table.style?.fill ?? table.style?.background
  return typeof fill === 'string' ? fill : '#ffffff'
}

export function documentTableBorderDefaults(table: DocumentTable, row: number) {
  const overrides = table.rows[row]?.borderDefaults
  return overrides ? { ...table.style?.borders, ...overrides } : table.style?.borders
}

export function documentTableRowSpacing(table: DocumentTable, index: number): number | undefined {
  const row = table.rows[index]
  const spacing = row?.cellSpacing ?? table.style?.inheritedRowCellSpacing ?? row?.defaultCellSpacing
    ?? table.style?.cellSpacing ?? table.style?.inheritedCellSpacing
  return spacing != null && Number.isFinite(spacing) && spacing >= 0 ? spacing : undefined
}

export function authoredCellBorder(grid: DocumentTableGrid, owner: DocumentTableGridCell, side: DocumentTableBorderSide): DocumentTableBorder | undefined {
  const outer = side === 'top' ? owner.row === 0 : side === 'bottom' ? owner.row + owner.rowSpan === grid.rowCount
    : side === 'left' ? owner.column === 0 : owner.column + owner.colSpan === grid.columnCount
  const tableSide = outer ? side : side === 'top' || side === 'bottom' ? 'insideHorizontal' : 'insideVertical'
  const border = owner.cell.style.borders?.[side] ?? grid.table.rows[owner.row]?.borderDefaults?.[tableSide] ?? grid.table.style?.borders?.[tableSide]
  if (border) assertDocumentTableBorder(border)
  return border
}

export function documentTableCellBorder(grid: DocumentTableGrid, owner: DocumentTableGridCell, side: DocumentTableBorderSide): DocumentTableBorder {
  return { ...(authoredCellBorder(grid, owner, side) ?? DOCUMENT_TABLE_DEFAULT_BORDER) }
}

/** Border resolution is for painting only. Editing and serialization keep the
 * independent values on both cells, including explicitly hidden sides. */
export function documentTablePaintBorder(primary?: DocumentTableBorder, secondary?: DocumentTableBorder): DocumentTableBorder {
  const visible = (border?: DocumentTableBorder) => !!border && border.width > 0 && border.color !== 'transparent'
  if (primary && visible(primary)) return { ...primary }
  if (secondary && visible(secondary)) return { ...secondary }
  return { ...(primary ?? secondary ?? DOCUMENT_TABLE_DEFAULT_BORDER) }
}

/** Only an inherited inside-horizontal edge can acquire a different outer
 * border on a traditional page break. Authored cell edges always win. */
export function documentTablePageFrameBorders(grid: DocumentTableGrid, owner: DocumentTableGridCell) {
  if (documentTableRowSpacing(grid.table, owner.row) !== undefined) return
  const defaults = documentTableBorderDefaults(grid.table, owner.row), inside = defaults?.insideHorizontal
  if (!defaults || !inside) return
  const result: Partial<Record<'top' | 'bottom', DocumentTableBorder>> = {}
  for (const side of ['top', 'bottom'] as const) {
    if (owner.cell.style.borders?.[side]) continue
    const row = side === 'top' ? owner.row - 1 : owner.row + owner.rowSpan
    if (row < 0 || row >= grid.rowCount) continue
    const neighbour = grid.cellAt(row, owner.column)
    const secondary = neighbour && authoredCellBorder(grid, neighbour, side === 'top' ? 'bottom' : 'top')
    const outer = defaults[side] ?? { ...inside, width: 0 }
    assertDocumentTableBorder(outer)
    result[side] = documentTablePaintBorder(outer, secondary)
  }
  return result.top || result.bottom ? result : undefined
}

export function documentTablePaintBorders(grid: DocumentTableGrid, owner: DocumentTableGridCell) {
  const independent = documentTableRowSpacing(grid.table, owner.row) !== undefined
  const side = (edge: DocumentTableBorderSide, neighbour: DocumentTableGridCell | undefined, opposite: DocumentTableBorderSide) =>
    independent ? { ...(authoredCellBorder(grid, owner, edge) ?? { ...DOCUMENT_TABLE_DEFAULT_BORDER, width: 0 }) }
      : documentTablePaintBorder(authoredCellBorder(grid, owner, edge), neighbour && authoredCellBorder(grid, neighbour, opposite))
  return {
    top: side('top', grid.cellAt(owner.row - 1, owner.column), 'bottom'),
    right: side('right', grid.cellAt(owner.row, owner.column + owner.colSpan), 'left'),
    bottom: side('bottom', grid.cellAt(owner.row + owner.rowSpan, owner.column), 'top'),
    left: side('left', grid.cellAt(owner.row, owner.column - 1), 'right'),
  }
}

export function documentTableCellBorders(grid: DocumentTableGrid, owner: DocumentTableGridCell): Record<DocumentTableBorderSide, DocumentTableBorder> {
  return { top: documentTableCellBorder(grid, owner, 'top'), right: documentTableCellBorder(grid, owner, 'right'),
    bottom: documentTableCellBorder(grid, owner, 'bottom'), left: documentTableCellBorder(grid, owner, 'left') }
}

/** Explicit column widths retain their actual size, including when the flow column changes. */
export function documentTableColumnWidths(table: DocumentTable, columnCount: number, availableWidth: number): number[] {
  if (!Number.isFinite(availableWidth) || availableWidth <= 0) throw new RangeError('表格可用宽度必须大于零')
  if (table.columnWidths?.length) {
    if (table.columnWidths.length !== columnCount || table.columnWidths.some(width => !Number.isFinite(width) || width <= 0)) throw new RangeError('表格列宽与网格不一致')
    return [...table.columnWidths]
  }
  const width = table.style?.width ?? availableWidth
  if (!Number.isFinite(width) || width <= 0) throw new RangeError('表格宽度必须大于零')
  return Array.from({ length: columnCount }, () => width / columnCount)
}

export function documentTablePreferredWidth(value: NonNullable<DocumentTable['style']>['preferredWidth'], reference: number): number | undefined {
  if (value?.type !== 'dxa' && value?.type !== 'pct') return
  const width = value.type === 'pct' ? reference * (value.value / 100) : value.value / 15
  return Number.isFinite(width) && width > 0 ? width : undefined
}

export function documentTableHasWidth(table: DocumentTable): boolean {
  return table.style?.width != null || documentTablePreferredWidth(table.style?.preferredWidth, 100) != null
}

/** A source grid with unspecified columns is projected for each host width.
 * Resolve positive constraints in row order. A later span only fills holes. */
export function resolveDocumentTableGridWidths(grid: DocumentTableGrid, available: number, frame = 0): number[] {
  const { table, columnCount } = grid, style = table.style
  const preferred = documentTablePreferredWidth(style?.preferredWidth, available)
  const target = (preferred ?? style?.width ?? available) - frame
  const source = style?.nativeGridTwips
  const sparse = source?.length === columnCount && target > 0
  const widths = sparse ? source.map(value => (value ?? 0) / 15) : documentTableColumnWidths(table, columnCount, available)
  if (sparse) {
    for (const owner of grid.anchors) {
      const request = documentTablePreferredWidth(owner.cell.style.preferredWidth, target)
      if (request == null) continue
      let remaining = request, holes = 0
      const end = owner.column + owner.colSpan
      for (let index = owner.column; index < end; index++) {
        remaining -= widths[index]!
        if (!widths[index]) holes++
      }
      if (holes && remaining > 0) for (let index = owner.column; index < end; index++) {
        if (!widths[index]) widths[index] = remaining / holes
      }
    }
    const holes = widths.filter(width => !width).length
    if (holes) {
      const share = Math.max(1, target - widths.reduce((sum, width) => sum + width, 0)) / holes
      widths.forEach((width, index) => { if (!width) widths[index] = share })
    }
  }
  // Authored CSS grids already exclude their frame. Only native tblW is an outer width.
  if (preferred != null && target > 0) {
    const total = widths.reduce((sum, width) => sum + width, 0)
    if (total > 0 && Math.abs(target - total) >= 0.01) return widths.map(width => width / total * target)
  }
  return widths
}

export function documentTableStartIndent(table: DocumentTable): number {
  return table.style?.align === 'right' || table.style?.align === 'center' ? 0 : table.style?.indent ?? 0
}

export function documentTableHorizontalOffset(table: DocumentTable, width: number, availableWidth: number, traditional = false): number {
  const indent = table.style?.indent ?? 0
  if (!Number.isFinite(indent)) throw new RangeError('表格缩进必须是有限 CSS px')
  const remaining = availableWidth - width
  const room = traditional && documentTableHasWidth(table) ? remaining : Math.max(0, remaining)
  return table.style?.align === 'center' ? room / 2 : table.style?.align === 'right' ? room : indent
}

export function documentTableRowProperties(table: DocumentTable, row: number): {
  height?: number; heightRule: 'auto' | 'atLeast' | 'exact'; allowSplit: boolean
} {
  const source = table.rows[row], legacy = table.rowStyles?.[row]
  const rawHeight = source?.height ?? legacy?.height ?? legacy?.heightPx
  const height = typeof rawHeight === 'number' ? rawHeight : undefined
  const rawRule = source?.heightRule ?? legacy?.heightRule
  const heightRule = rawRule === 'auto' || rawRule === 'exact' || rawRule === 'atLeast' ? rawRule : height === undefined ? 'auto' : 'atLeast'
  if (height !== undefined && (!Number.isFinite(height) || height <= 0)) throw new RangeError('表格行高必须大于零')
  return { height, heightRule, allowSplit: source?.allowSplit ?? (legacy?.allowSplit !== false) }
}

export interface DocumentTableRowPropertiesPatch {
  height?: number
  heightRule?: 'auto' | 'atLeast' | 'exact'
  allowSplit?: boolean
  /** Height-only resize retains its existing atLeast default unless explicitly preserved. */
  preserveHeightRule?: boolean
}

export function assertDocumentTableRowPropertiesPatch(table: DocumentTable, rows: readonly number[], patch: DocumentTableRowPropertiesPatch): void {
  if (patch.height !== undefined && (!Number.isFinite(patch.height) || patch.height <= 0)) throw new RangeError('表格行高必须为正 CSS px')
  if (patch.heightRule !== undefined && !['auto', 'atLeast', 'exact'].includes(patch.heightRule)) throw new TypeError('表格行高规则无效')
  if (patch.allowSplit !== undefined && typeof patch.allowSplit !== 'boolean') throw new TypeError('表格跨页拆行参数无效')
  if (patch.preserveHeightRule !== undefined && typeof patch.preserveHeightRule !== 'boolean') throw new TypeError('表格行高保留参数无效')
  if (patch.height === undefined && patch.heightRule === undefined && patch.allowSplit === undefined) throw new RangeError('请更改至少一项行属性')
  for (const row of rows) {
    if (!Number.isSafeInteger(row) || row < 0 || row >= table.rows.length) throw new RangeError('表格尺寸行超出范围')
    if (patch.heightRule !== undefined && patch.heightRule !== 'auto' && patch.height === undefined && documentTableRowProperties(table, row).height === undefined) {
      throw new RangeError('所选行包含自动行高，请输入固定值或最小行高')
    }
  }
}

/** Validate the whole patch first so an invalid later row cannot leave a partial edit. */
export function applyDocumentTableRowPropertiesPatch(table: DocumentTable, rows: readonly number[], patch: DocumentTableRowPropertiesPatch): void {
  assertDocumentTableRowPropertiesPatch(table, rows, patch)
  for (const row of rows) {
    const source = table.rows[row]!, previousRule = documentTableRowProperties(table, row).heightRule
    if (patch.height !== undefined) source.height = patch.height
    if (patch.heightRule !== undefined) source.heightRule = patch.heightRule
    else if (patch.height !== undefined) source.heightRule = patch.preserveHeightRule ? previousRule : 'atLeast'
    if (patch.allowSplit !== undefined) source.allowSplit = patch.allowSplit
  }
}
