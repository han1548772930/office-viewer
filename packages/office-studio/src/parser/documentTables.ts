import { DocBlockType, DocColumnType, isDocumentTableColumnType } from '../domain/document-kinds'
import { documentTableAppearanceSlots } from '../features/document/model/document-table-merge-origin'
import { cellBaseline } from '../features/document/model/document-table-native-cell'
import { isDocumentCellTextDirection } from '../features/document/model/document-model'
import type { DocumentBlock } from '../domain/model'
import type {
  DocumentCell, DocumentTable, DocumentTableBorder, DocumentTableBorders, DocumentTableCellMargin,
  DocumentTableCellStyle, DocumentTableColumnTypeConfig, DocumentTableRow, DocumentTableStyle,
} from '../features/document/model/document-model'
import { documentTableGrid } from '../features/document/model/document-table-grid'
import { assertDocumentTableContinuationRows } from '../features/document/model/document-table-continuations'
import { assertDocumentTablePositioning, copyDocumentTablePositioning } from '../features/document/model/document-table-positioning'
import {
  assertDocumentTableBorder, assertDocumentTableColor, assertDocumentTableColumnType, assertDocumentTableMargin,
  DOCUMENT_TABLE_DEFAULT_BORDER, documentTableCellMargin, resolveDocumentTableGridWidths, documentTableColumnWidths, documentTableRowProperties,
} from '../features/document/model/document-table-style'
import { array, record, text } from './validation'
import { normalizeParsedDocumentBlockGroup } from './documentAuxiliaryContent'

type NormalizeBlock = (raw: unknown, id: string) => DocumentBlock
const sides = ['top', 'right', 'bottom', 'left'] as const
const borderSides = ['top', 'right', 'bottom', 'left', 'insideHorizontal', 'insideVertical'] as const
const twips = (px: number): number => Math.round(px * 15)
const nativeStyleKeys = new Set([
  'fill', 'background', 'backgroundColor', 'verticalAlign', 'margin', 'marginSides', 'marginTwips', 'borders',
  'align', 'alignment', 'sourceAlignment', 'sourceInheritedAlignment', 'indent', 'indentTwips', 'offsetY', 'floating', 'positioning',
  'width', 'widthTwips', 'nativeGridTwips', 'preferredWidth', 'sourceWidth', 'layout', 'cellMargin', 'cellMarginTwips', 'columnWidthsTwips',
  'gridSpan', 'rowSpan', 'vMergeContinuation', 'textDirection', 'sourceTextDirection', 'noWrap', 'sourceNoWrap', 'tcHideMark', 'tcFitText',
  'styleId', 'sourceStyleId', 'sourceLook', 'bidiVisual', 'sourceBidiVisual', 'sourceInheritedBidiVisual',
  'cellSpacing', 'cellSpacingTwips', 'inheritedCellSpacing', 'inheritedRowCellSpacing', 'nativeTableExceptions', 'collapsedGridColumns', 'nativeProperties', 'nativeContinuations', 'nativeContinuationContent',
  'height', 'heightPx', 'heightTwips', 'heightRule', 'allowSplit', 'cantSplit', 'isHeader', 'sourceInheritedHeader',
  'gridBefore', 'gridAfter', 'widthBefore', 'widthAfter', 'sourceRowGeometry',
])

function retainedStyle(saved: unknown, current: Record<string, unknown>): Record<string, unknown> {
  return { ...Object.fromEntries(Object.entries(record(saved)).filter(([key]) => !nativeStyleKeys.has(key))), ...current }
}

function integer(value: unknown, label: string, fallback?: number): number {
  if (value === undefined || value === null) {
    if (fallback !== undefined) return fallback
    throw new TypeError(`文档表格 ${label} 缺失`)
  }
  if (typeof value !== 'number' || !Number.isSafeInteger(value) || value < 0) throw new RangeError(`文档表格 ${label} 必须为非负安全整数`)
  return value
}

function optionalNumber(value: unknown, label: string, positive = false): number | undefined {
  if (value === undefined || value === null) return undefined
  if (typeof value !== 'number' || !Number.isFinite(value) || positive && value <= 0) throw new RangeError(`文档表格 ${label} 数值无效`)
  return value
}

function positiveNumber(value: unknown, label: string): number {
  const number = optionalNumber(value, label, true)
  if (number === undefined) throw new TypeError(`文档表格 ${label} 缺失`)
  return number
}

function id(value: unknown, fallback: string): string {
  if (value === undefined || value === null) return fallback
  if (typeof value !== 'string' || !value.trim() || value.length > 4096) throw new TypeError('文档表格标识无效')
  return value
}

function nativeColor(value: unknown, fallback: string): string {
  if (value === undefined || value === null || value === 'auto') return fallback
  if (typeof value !== 'string') throw new TypeError('文档表格原生颜色无效')
  return /^[\da-f]{6}(?:[\da-f]{2})?$/i.test(value) ? `#${value}` : value
}

function margin(value: unknown, native: boolean, fallback?: DocumentTableCellMargin): DocumentTableCellMargin | undefined {
  if (value === undefined || value === null) return fallback ? { ...fallback } : undefined
  const raw = record(value), result = { top: 0, right: 0, bottom: 0, left: 0 }
  for (const side of sides) {
    const value = optionalNumber(raw[native ? `${side}Twips` : side], `边距 ${side}`)
    result[side] = value === undefined ? fallback?.[side] ?? 0 : native ? value / 15 : value
  }
  assertDocumentTableMargin(result)
  return result
}

function border(value: unknown): DocumentTableBorder {
  const raw = record(value)
  const type = text(raw.type)
  const width = optionalNumber(raw.width, '边框宽度') ?? (type === 'nil' || type === 'none' ? 0 : (optionalNumber(raw.sizeEighthPt, '原生边框宽度') ?? 4) / 6)
  const style = raw.style === 'dot' || type === 'dotted' ? 'dot' : raw.style === 'dash' || type === 'dashed' || type === 'dashSmallGap' ? 'dash' : 'solid'
  const result: DocumentTableBorder = { ...raw, width, style, color: nativeColor(raw.color, '#000000') }
  assertDocumentTableBorder(result)
  return result
}

function borders(value: unknown, table: boolean, sparse = false): DocumentTableBorders {
  const raw = record(value), result: DocumentTableBorders = {}
  for (const side of table ? borderSides : sides) {
    const source = raw[side] ?? raw[side === 'insideHorizontal' ? 'insideH' : side === 'insideVertical' ? 'insideV' : side]
    if (source !== undefined && source !== null) result[side] = border(source)
    else if (table && !sparse) result[side] = { width: 0, color: '#000000', style: 'solid' }
  }
  return result
}

function spacing(value: unknown): number | undefined {
  const px = optionalNumber(value, '单元格间距')
  if (px !== undefined && (px < 0 || px * 15 > 2147483647)) throw new RangeError('文档表格单元格间距越界')
  return px
}

function nativeSpacing(native: Record<string, unknown>, style: Record<string, unknown> = {}): number | undefined {
  if (!('cellSpacingTwips' in native) && style.cellSpacing != null) return spacing(style.cellSpacing)
  const raw = 'cellSpacingTwips' in native ? native.cellSpacingTwips : style.cellSpacingTwips
  return raw == null ? undefined : spacing(integer(raw, '原生单元格间距') / 15)
}

function preferredWidth(value: unknown): DocumentTableStyle['preferredWidth'] {
  if (value == null) return
  const width = record(value), type = width.type
  if (type === 'auto' || type === 'nil') return { type }
  if ((type !== 'pct' && type !== 'dxa') || typeof width.value !== 'number' || !Number.isFinite(width.value) || width.value < 0) {
    throw new RangeError('表格原生首选宽度无效')
  }
  return { type, value: width.value }
}

function tableStyle(value: unknown, background: unknown, native: Record<string, unknown> = {}): DocumentTableStyle {
  const raw = record(value)
  const preferred = preferredWidth(raw.preferredWidth)
  const twipWidth = preferred?.type === 'dxa' ? preferred.value : preferred ? undefined : optionalNumber(raw.widthTwips, '原生宽度')
  const width = optionalNumber(raw.width, '宽度', true) ?? (twipWidth ? positiveNumber(twipWidth, '原生宽度') / 15 : undefined)
  const indent = optionalNumber(raw.indent, '缩进') ?? (optionalNumber(raw.indentTwips, '原生缩进') ?? 0) / 15
  const floating = record(raw.floating)
  const offsetY = optionalNumber(raw.offsetY, '垂直偏移') ?? (optionalNumber(floating.yTwips, '原生垂直偏移') === undefined ? undefined : Number(floating.yTwips) / 15)
  const align = raw.align ?? raw.alignment ?? 'left'
  if (align !== 'left' && align !== 'center' && align !== 'right') throw new TypeError('文档表格对齐方式无效')
  const layout = raw.layout === 'autofit' || raw.layout === 'auto' ? 'auto' : raw.layout === undefined || raw.layout === 'fixed' ? 'fixed' : undefined
  if (!layout) throw new TypeError('文档表格布局方式无效')
  const result: DocumentTableStyle = { ...raw, align, indent, layout,
    ...(width === undefined ? {} : { width }), ...(offsetY === undefined ? {} : { offsetY }),
    cellMargin: margin(raw.cellMargin ?? raw.cellMarginTwips, raw.cellMargin === undefined, { top: 0, right: 7.2, bottom: 0, left: 7.2 }),
    borders: borders(raw.borders, true),
  }
  if (preferred) result.preferredWidth = preferred
  const inherited = record(native.styleSpacing)
  const cellSpacing = nativeSpacing(native, inherited.tableTwips == null ? raw : {})
  delete result.cellSpacingTwips
  if (cellSpacing !== undefined) result.cellSpacing = cellSpacing
  else delete result.cellSpacing
  const fill = raw.fill ?? raw.background ?? background
  if (fill !== undefined && fill !== null) result.fill = nativeColor(fill, '#ffffff')
  return result
}

function cellStyle(value: unknown, property?: Record<string, unknown>): DocumentTableCellStyle {
  const raw = record(value), result: DocumentTableCellStyle = { ...raw }
  const flags = record(property?.directCellFlags)
  for (const field of ['tcHideMark', 'tcFitText', 'noWrap'] as const) {
    const flag = flags[field] ?? raw[field]
    if (flag == null) delete result[field]
    else if (typeof flag === 'boolean') result[field] = flag
    else throw new TypeError('文档单元格开关无效')
  }
  const direction = property?.directTextDirection ?? raw.textDirection
  if (direction == null) delete result.textDirection
  else if (isDocumentCellTextDirection(direction)) result.textDirection = direction
  else throw new TypeError('文档单元格文字方向无效')
  const preferred = preferredWidth(raw.preferredWidth)
  if (preferred) result.preferredWidth = preferred
  const fill = raw.fill ?? raw.background ?? raw.backgroundColor
  if (fill !== undefined && fill !== null) result.fill = nativeColor(fill, '#ffffff')
  if (raw.verticalAlign !== undefined && !['top', 'center', 'bottom'].includes(String(raw.verticalAlign))) throw new TypeError('文档单元格垂直对齐无效')
  result.verticalAlign = raw.verticalAlign === 'center' || raw.verticalAlign === 'bottom' ? raw.verticalAlign : 'top'
  const native = property?.directMarginTwips ?? raw.marginTwips
  const physical = property?.directMarginTwips != null || raw.margin === undefined
  const cellMargin = margin(physical ? native : raw.margin, physical)
  if (cellMargin && physical) {
    const specified = sides.filter(side => record(native)[`${side}Twips`] != null)
    if (specified.length) {
      result.margin = cellMargin
      if (specified.length !== sides.length) result.marginSides = specified
    } else delete result.margin
  } else if (cellMargin) result.margin = cellMargin
  result.borders = borders(raw.borders, false)
  return result
}

function validateStyle(style: DocumentTableStyle | DocumentTableCellStyle, table: boolean): void {
  preferredWidth(style.preferredWidth)
  for (const key of ['fill', 'background'] as const) {
    const value = style[key]
    if (value !== undefined) { if (typeof value !== 'string') throw new TypeError('文档表格背景颜色无效'); assertDocumentTableColor(value) }
  }
  if (!table) {
    const cell = style as DocumentTableCellStyle, direct = cell.marginSides
    for (const field of ['tcHideMark', 'tcFitText', 'noWrap'] as const) {
      if (cell[field] !== undefined && typeof cell[field] !== 'boolean') throw new TypeError('文档单元格开关无效')
    }
    if (cell.textDirection !== undefined && !isDocumentCellTextDirection(cell.textDirection)) throw new TypeError('文档单元格文字方向无效')
    if (direct !== undefined && (!cell.margin || !Array.isArray(direct) || !direct.length || new Set(direct).size !== direct.length
      || direct.some(side => !sides.includes(side)))) throw new TypeError('文档单元格内边距覆盖方向无效')
  }
  const edge = table ? (style as DocumentTableStyle).cellMargin : (style as DocumentTableCellStyle).margin
  if (edge !== undefined) assertDocumentTableMargin(edge)
  if (style.borders !== undefined) {
    if (!style.borders || typeof style.borders !== 'object' || Array.isArray(style.borders)) throw new TypeError('文档表格边框集合无效')
    const allowed: readonly string[] = table ? borderSides : sides
    for (const [side, value] of Object.entries(style.borders)) {
      if (!allowed.includes(side)) continue
      if (!value || typeof value.width !== 'number' || typeof value.color !== 'string') throw new TypeError('文档表格边框属性无效')
      assertDocumentTableBorder(value)
    }
  }
  if (table) {
    const value = style as DocumentTableStyle
    spacing(value.cellSpacing)
    if (value.align !== undefined && !['left', 'center', 'right'].includes(value.align)) throw new TypeError('文档整表对齐无效')
    if (value.layout !== undefined && !['auto', 'fixed'].includes(value.layout)) throw new TypeError('文档整表布局无效')
    optionalNumber(value.width, '宽度', true); optionalNumber(value.indent, '缩进'); optionalNumber(value.offsetY, '垂直偏移')
    if (value.positioning !== undefined) assertDocumentTablePositioning(value.positioning)
  } else if (style.verticalAlign !== undefined && !['top', 'center', 'bottom'].includes(String(style.verticalAlign))) throw new TypeError('文档单元格垂直对齐无效')
}

function officeSource(details: Record<string, unknown>): Record<string, unknown> | undefined {
  if (details.officeTable === undefined) return undefined
  const source = record(details.officeTable)
  if (source.version !== 1 || typeof source.nativeMatches !== 'boolean' || typeof source.topologyMatches !== 'boolean'
    || !source.data || typeof source.data !== 'object' || Array.isArray(source.data)
    || typeof source.tableId !== 'string' || !source.tableId.trim() || source.tableId.length > 4096
    || source.nativeMatches && !source.topologyMatches) throw new TypeError('文档表格来源协议无效')
  return source
}

export function normalizedDocumentTableId(value: unknown, fallback: string): string {
  const raw = record(value), source = officeSource(record(raw.details))
  return source ? id(source.tableId, fallback) : id(raw.id, fallback)
}

function propertySource(value: unknown, baseline: Record<string, unknown>): Record<string, unknown> | undefined {
  if (value === undefined || value === null) return undefined
  const source = record(value), namespaces = record(source.namespaces)
  if (source.version !== 1 || typeof source.propertiesXml !== 'string' || source.propertiesXml.length > 16 * 1024 * 1024
    || !source.namespaces || typeof source.namespaces !== 'object' || Array.isArray(source.namespaces)
    || Object.values(namespaces).some(value => typeof value !== 'string')) throw new TypeError('文档表格原生属性来源无效')
  return { ...source, namespaces: { ...namespaces }, baseline }
}

function tableBaseline(table: DocumentTable, widths: number[]): Record<string, unknown> {
  const style = table.style ?? {}, nativeWidths = widths.map(twips)
  const effectiveBorders = Object.fromEntries(borderSides.map(side => [side, borderBaseline(style.borders?.[side] ?? DOCUMENT_TABLE_DEFAULT_BORDER)]))
  return { preferredWidth: style.preferredWidth ?? null, tblW: [nativeWidths.reduce((sum, width) => sum + width, 0), nativeWidths], jc: style.align ?? 'left', tblInd: style.indent ?? 0,
    tblCellSpacing: style.cellSpacing ?? null, tblLayout: style.layout ?? 'fixed', tblCellMar: sides.map(side => documentTableCellMargin(table)[side]), tblBorders: effectiveBorders,
    shd: style.fill ?? style.background ?? null, tblpPr: style.positioning ?? [style.offsetY ?? null, style.indent ?? 0],
    tblOverlap: style.positioning?.allowOverlap ?? null }
}

export function normalizePreviousTableProperties(value: unknown, current: DocumentTable): DocumentTableStyle {
  const raw = record(value), style = retainedStyle(current.style, tableStyle(raw.style, raw.backgroundColor, raw)) as DocumentTableStyle
  if (current.style?.inheritedCellSpacing !== undefined && !('cellSpacingTwips' in raw)) delete style.cellSpacing
  if (raw.positioning != null) {
    assertDocumentTablePositioning(raw.positioning)
    style.positioning = copyDocumentTablePositioning(raw.positioning)
  }
  // Keep the current grid. A prior tblW belongs to tblPrChange, including
  // percentage and automatic units that have no absolute CSS width.
  if (style.preferredWidth == null && !raw.nativeProperties && current.style?.width !== undefined) style.width = current.style.width
  const table = { ...current, style }
  const width = style.width ?? (current.columnWidths?.length ? current.columnWidths.reduce((sum, width) => sum + width, 0) : 600)
  const effectiveWidths = documentTableColumnWidths(table, documentTableGrid(table).columnCount, width)
  const source = propertySource(raw.nativeProperties, tableBaseline(table, effectiveWidths))
  if (source) style.nativeProperties = source
  validateStyle(style, true)
  return style
}

export function normalizePreviousTableRowProperties(value: unknown, isHeader: boolean) {
  const raw = record(value), style = record(raw.style)
  const twipHeight = optionalNumber(style.heightTwips, '原生行高')
  const height = optionalNumber(style.height ?? style.heightPx, '行高', true) ?? (twipHeight && twipHeight > 0 ? twipHeight / 15 : undefined)
  const heightRule = style.heightRule ?? (height === undefined ? 'auto' : 'atLeast')
  if (heightRule !== 'auto' && heightRule !== 'atLeast' && heightRule !== 'exact' || heightRule !== 'auto' && height === undefined) {
    throw new TypeError('修订的文档表格行高规则无效')
  }
  const allowSplit = style.cantSplit !== true
  const cellSpacing = nativeSpacing(raw, style)
  const nativeProperties = propertySource(raw.nativeProperties, { tblCellSpacing: cellSpacing ?? null, trHeight: [height ?? null, heightRule], cantSplit: allowSplit, tblHeader: isHeader })
  return { ...(cellSpacing === undefined ? {} : { cellSpacing }), ...(height === undefined ? {} : { height }), heightRule, allowSplit, ...(nativeProperties ? { nativeProperties } : {}) }
}

export function normalizePreviousTableCellProperties(value: unknown, table: DocumentTable, owner: ReturnType<typeof documentTableGrid>['anchors'][number]): DocumentTableCellStyle {
  const raw = record(value), style = cellStyle(raw.style, raw)
  const widths = documentTableColumnWidths(table, documentTableGrid(table).columnCount, table.style?.width ?? 600)
  const width = widths.slice(owner.column, owner.column + owner.colSpan).reduce((total, entry) => total + twips(entry), 0)
  const nativeProperties = propertySource(raw.nativeProperties, cellBaseline(table, { ...owner.cell, style }, width))
  if (nativeProperties) style.nativeProperties = nativeProperties
  validateStyle(style, false)
  return style
}

function borderBaseline(border: DocumentTableBorder): Record<string, unknown> {
  return { width: border.width, color: border.color, style: border.style }
}

function authoredTypes(value: unknown, count: number): Record<number, DocumentTableColumnTypeConfig> | undefined {
  if (value === undefined || value === null) return undefined
  if (typeof value !== 'object' || Array.isArray(value)) throw new TypeError('文档表格列类型集合无效')
  const result: Record<number, DocumentTableColumnTypeConfig> = {}
  for (const [column, entry] of Object.entries(value)) {
    const index = Number(column), raw = record(entry)
    if (!Number.isSafeInteger(index) || index < 0 || index >= count || String(index) !== column) throw new RangeError('文档表格列类型超出逻辑网格')
    const type = raw.type
    if (!isDocumentTableColumnType(type)) throw new TypeError('文档表格列类型无效')
    const options = raw.dropdownOptions === undefined ? undefined : array(raw.dropdownOptions).map(value => {
      const raw = record(value)
      if (typeof raw.id !== 'string' || typeof raw.label !== 'string' || raw.color !== undefined && typeof raw.color !== 'string') throw new TypeError('文档表格下拉选项无效')
      return { id: raw.id, label: raw.label, ...(typeof raw.color === 'string' ? { color: raw.color } : {}) }
    })
    if (raw.dropdownOptions !== undefined && !Array.isArray(raw.dropdownOptions)) throw new TypeError('文档表格下拉选项必须为数组')
    const config: DocumentTableColumnTypeConfig = { type, ...(options ? { dropdownOptions: options } : {}) }
    assertDocumentTableColumnType(config); result[index] = config
  }
  return result
}

function cellBlocks(source: Record<string, unknown>, cellId: string, property: Record<string, unknown> | undefined,
  normalizeBlock: NormalizeBlock): DocumentBlock[] {
  let blocks = normalizeParsedDocumentBlockGroup(array(source.children), `${cellId}-block`, normalizeBlock)
  const lastSource = record(array(source.children).at(-1)), lastBlock = blocks.at(-1)
  if (property?.syntheticTail === true && lastBlock?.type === DocBlockType.Paragraph && lastBlock.runs.every(run => !run.text)
    && record(lastSource.details).nativeContentControlAnchor !== true
    && !array(lastSource.children).length && array(record(lastSource.details).inlines).every(inline => record(inline).type === DocColumnType.Text && !text(record(inline).text))) blocks = blocks.slice(0, -1)
  if (!blocks.length && source.children === undefined && text(source.content)) blocks = [normalizeBlock({ type: 'text', content: source.content }, `${cellId}-text`)]
  return blocks
}

function horizontalMergeProvenance(cell: DocumentCell, rowId: string, property: Record<string, unknown> | undefined): void {
  if (property?.sourceHorizontalMerge === undefined) return
  const source = record(property.sourceHorizontalMerge)
  if (source.version !== 1 || !Array.isArray(source.members) || source.members.length < 2) throw new TypeError('文档表格横向合并来源协议无效')
  const previous = record(cell.style.nativeHorizontalMergeSource)
  const rows = array(previous.rows).map(record).filter(row => row.rowId !== rowId)
  // Provenance never assigns grid ownership or revives old text. Actual member
  // bodies have already been joined by Rust, with their paragraph IDs intact.
  cell.style.nativeHorizontalMergeSource = { version: 1, rows: [...rows, { rowId, members: source.members }] }
}

/** No placeholder cells, span clamps or compacting of fully covered rows. */
export function normalizeDocumentTable(value: unknown, tableId: string, normalizeBlock: NormalizeBlock): DocumentTable {
  const raw = record(value), details = record(raw.details), native = record(details.nativeTableProperties)
  if (details.nativeTableProperties !== undefined && (native.version !== 1 || !Array.isArray(native.rows))) throw new TypeError('文档表格原生属性协议无效')
  const source = officeSource(details), authored = record(source?.data)
  const sourceCells: Record<string, unknown>[] = []
  for (const child of array(raw.children)) {
    const item = record(child)
    if (item.type === 'table_head') sourceCells.push(...array(item.children).map(record))
    else if (item.type === 'table_cell') sourceCells.push(item)
  }
  const indexed = sourceCells.map((cell, index) => {
    const details = record(cell.details)
    const row = integer(details.rowIndex, 'rowIndex', 0)
    const rowSpan = integer(details.rowSpan, 'rowSpan', 1), colSpan = integer(details.columnSpan, 'columnSpan', 1)
    if (rowSpan < 1 || colSpan < 1 || colSpan > 512) throw new RangeError('文档表格跨度无效或超过逻辑列预算')
    return { cell, index, details, row, rowSpan, colSpan, column: details.columnIndex === undefined ? undefined : integer(details.columnIndex, 'columnIndex'),
      continuation: record(details.style).vMergeContinuation === true }
  })
  const inferredRows = indexed.reduce((count, cell) => Math.max(count, cell.row + (cell.continuation ? 1 : cell.rowSpan)), 0)
  const rowCount = integer(details.rowCount, 'rowCount', inferredRows)
  if (!rowCount || rowCount > 10_000 || indexed.some(cell => cell.row >= rowCount || !cell.continuation && cell.row + cell.rowSpan > rowCount)) throw new RangeError('文档表格实际行数或跨行范围无效')
  if (native.rows !== undefined && array(native.rows).length !== rowCount) throw new RangeError('文档表格原生行数与实际行数不一致')
  const declaredColumnCount = details.columnCount === undefined ? undefined : integer(details.columnCount, 'columnCount')
  const explicitColumnCount = indexed.reduce((count, source) => Math.max(count, (source.column ?? 0) + source.colSpan), 0)
  if (explicitColumnCount > 512 || declaredColumnCount !== undefined && (declaredColumnCount < 1 || declaredColumnCount > 512)
    || rowCount * Math.max(explicitColumnCount, declaredColumnCount ?? 0) > 1_000_000) throw new RangeError('文档表格逻辑网格超过资源预算')
  const rawRows = array(details.rowStyles)
  const rows: DocumentTableRow[] = Array.from({ length: rowCount }, (_, index): DocumentTableRow => {
    const style = record(rawRows[index]), height = optionalNumber(style.height ?? style.heightPx, '行高', true)
      ?? (optionalNumber(style.heightTwips, '原生行高', true) === undefined ? undefined : Number(style.heightTwips) / 15)
    const rawRule = style.heightRule
    if (rawRule !== undefined && rawRule !== 'auto' && rawRule !== 'atLeast' && rawRule !== 'exact') throw new TypeError('文档表格行高规则无效')
    if (style.allowSplit !== undefined && typeof style.allowSplit !== 'boolean' || style.cantSplit !== undefined && typeof style.cantSplit !== 'boolean') throw new TypeError('文档表格跨页拆行设置无效')
    return { id: `${tableId}-row-${index}`, cells: [], ...(height === undefined ? {} : { height }),
      heightRule: rawRule ?? (height === undefined ? 'auto' : 'atLeast'), allowSplit: typeof style.allowSplit === 'boolean' ? style.allowSplit : style.cantSplit !== true, style: { ...style } }
  })
  const table: DocumentTable = { rows, style: tableStyle(details.style, native.backgroundColor, native), rowStyles: rawRows.map(value => ({ ...record(value) })) }
  const widths = record(details.style).columnWidthsTwips ?? details.columnWidthsTwips
  if (widths !== undefined && widths !== null) {
    if (!Array.isArray(widths)) throw new TypeError('文档表格原生列宽必须为数组')
    if (widths.some(value => value == null || value === 0)) {
      table.style!.nativeGridTwips = widths.map(value => value == null ? null : integer(value, '原生列宽'))
    } else table.columnWidths = widths.map(value => positiveNumber(value, '原生列宽') / 15)
  } else if (details.columnWidths !== undefined) {
    if (!Array.isArray(details.columnWidths)) throw new TypeError('文档表格列宽必须为数组')
    table.columnWidths = details.columnWidths.map(value => positiveNumber(value, '列宽'))
  }
  let headerCount = 0
  while (headerCount < rowCount && record(rawRows[headerCount]).isHeader === true) headerCount++
  table.headerRowCount = integer(details.headerRowCount, 'headerRowCount', headerCount)
  const nativeCellSources = new Map<string, Record<string, unknown>>()
  array(native.rows).forEach((row, rowIndex) => array(record(row).cells).forEach(cell => {
    const source = record(cell)
    const key = `${rowIndex}:${integer(source.columnIndex, '原生列索引')}`
    if (nativeCellSources.has(key)) throw new RangeError('文档表格原生单元格来源重复')
    nativeCellSources.set(key, source)
  }))
  for (const source of indexed.filter(source => !source.continuation)) {
    const cellId = id(source.cell.id, `${tableId}-cell-${source.index}`)
    const property = source.column === undefined ? undefined : nativeCellSources.get(`${source.row}:${source.column}`)
    const blocks = cellBlocks(source.cell, cellId, property, normalizeBlock)
    rows[source.row]!.cells.push({ id: cellId, blocks, rowSpan: source.rowSpan, colSpan: source.colSpan,
      ...(source.column === undefined ? {} : { columnIndex: source.column }), style: cellStyle(source.details.style, property) })
  }
  let grid = documentTableGrid(table)
  for (const owner of grid.anchors) owner.cell.columnIndex ??= owner.column
  const declaredColumns = declaredColumnCount ?? grid.columnCount
  if (declaredColumns !== grid.columnCount) throw new RangeError('文档表格声明列数与实际网格不一致')
  const sparse = native.sparseGridTwips ?? table.style?.nativeGridTwips
  if (Array.isArray(sparse) && sparse.length === grid.columnCount && sparse.some(value => value == null || value === 0)) {
    table.style!.nativeGridTwips = sparse.map(value => value == null ? null : integer(value, '原生网格列宽'))
    // Keep a stable positive edit/export baseline. Layout reprojects the sparse grid for each column host.
    table.columnWidths = resolveDocumentTableGridWidths(grid, table.style?.width ?? 600)
  } else if (table.style?.nativeGridTwips) throw new RangeError('原生稀疏列宽与网格不一致')
  if (source?.topologyMatches === true) {
    const authoredRows = array(authored.rows)
    if (authoredRows.length !== rowCount) throw new RangeError('文档表格来源的实际行数不一致')
    for (const [index, row] of rows.entries()) {
      const saved = record(authoredRows[index]), cells = array(saved.cells)
      if (cells.length !== row.cells.length) throw new RangeError('文档表格来源的锚点数量不一致')
      row.id = id(saved.id, row.id)
      Object.assign(row, Object.fromEntries(Object.entries(saved).filter(([key]) => !['id', 'cells', 'height', 'heightRule', 'allowSplit', 'cellSpacing', 'defaultCellSpacing', 'cellMargin', 'borderDefaults', 'style'].includes(key))))
      row.style = retainedStyle(saved.style, row.style ?? {})
      row.cells.forEach(cell => {
        const saved = cells.map(record).find(saved => integer(saved.columnIndex, '来源列索引') === cell.columnIndex)
        if (!saved || integer(saved.rowSpan, '来源跨行数') !== cell.rowSpan || integer(saved.colSpan, '来源跨列数') !== cell.colSpan) throw new RangeError('文档表格来源的锚点跨度不一致')
        cell.id = id(saved.id, cell.id)
        Object.assign(cell, Object.fromEntries(Object.entries(saved).filter(([key]) => !['id', 'blocks', 'columnIndex', 'rowSpan', 'colSpan', 'style'].includes(key))))
        if (source.nativeMatches === true) cell.style = { ...record(saved.style) }
        else {
          cell.style = retainedStyle(saved.style, cell.style)
          // Native geometry or formatting changed. Old projected styles must
          // never overwrite current Word properties on the next split.
          if (cell.mergeOrigin) {
            cell.style.staleMergeOrigin = cell.mergeOrigin
            delete cell.mergeOrigin
          }
        }
      })
      if (source.nativeMatches === true) {
        row.style = { ...record(saved.style) }
        delete row.height; delete row.heightRule; delete row.allowSplit
        if (saved.height !== undefined) row.height = optionalNumber(saved.height, '来源行高', true)
        if (saved.heightRule !== undefined) {
          if (saved.heightRule !== 'auto' && saved.heightRule !== 'atLeast' && saved.heightRule !== 'exact') throw new TypeError('文档表格来源行高规则无效')
          row.heightRule = saved.heightRule
        }
        if (saved.allowSplit !== undefined) { if (typeof saved.allowSplit !== 'boolean') throw new TypeError('文档表格来源拆行设置无效'); row.allowSplit = saved.allowSplit }
      }
    }
    table.columnTypes = authoredTypes(authored.columnTypes, grid.columnCount)
    Object.assign(table, Object.fromEntries(Object.entries(authored).filter(([key]) => !['rows', 'style', 'columnWidths', 'rowStyles', 'headerRowCount', 'titleRow', 'columnTypes'].includes(key))))
    if (authored.titleRow !== undefined) { if (typeof authored.titleRow !== 'boolean') throw new TypeError('文档表格标题行设置无效'); table.titleRow = authored.titleRow }
    if (source.nativeMatches === true) {
      table.style = { ...record(authored.style) }
      if (authored.columnWidths !== undefined) {
        if (!Array.isArray(authored.columnWidths)) throw new TypeError('文档表格来源列宽必须为数组')
        table.columnWidths = authored.columnWidths.map(value => positiveNumber(value, '来源列宽'))
      } else delete table.columnWidths
      table.headerRowCount = integer(authored.headerRowCount, '来源表头行数', 0)
      if (authored.rowStyles !== undefined) { if (!Array.isArray(authored.rowStyles)) throw new TypeError('文档表格来源行样式必须为数组'); table.rowStyles = authored.rowStyles.map(value => ({ ...record(value) })) }
    } else table.style = retainedStyle(authored.style, table.style ?? {})
    grid = documentTableGrid(table)
  }
  // The table signature covers tbl, not the external styles part. Always read
  // the current cascade, even when the authored geometry still matches.
  if (native.version === 1 && table.style) {
    const style = table.style, inherited = record(native.styleSpacing)
    delete style.inheritedCellSpacing
    delete style.inheritedRowCellSpacing
    if (inherited.tableTwips != null) style.inheritedCellSpacing = nativeSpacing({ cellSpacingTwips: inherited.tableTwips })
    if (inherited.rowTwips != null) style.inheritedRowCellSpacing = nativeSpacing({ cellSpacingTwips: inherited.rowTwips })
  }
  if (native.positioning != null && table.style?.positioning === undefined) {
    assertDocumentTablePositioning(native.positioning)
    table.style = { ...table.style, positioning: copyDocumentTablePositioning(native.positioning) }
  }
  validateStyle(table.style ?? {}, true)
  for (const row of rows) for (const cell of row.cells) validateStyle(cell.style, false)
  const nativeWidth = table.columnWidths?.reduce((sum, width) => sum + width, 0)
  const effectiveWidths = documentTableColumnWidths(table, grid.columnCount, table.style?.width ?? (nativeWidth && nativeWidth > 0 ? nativeWidth : 600))
  const tableSource = propertySource(native.nativeProperties, tableBaseline(table, effectiveWidths))
  if (tableSource) table.style = { ...table.style, nativeProperties: tableSource }
  rows.forEach((row, index) => {
    const values = documentTableRowProperties(table, index)
    const actual = record(array(native.rows)[index]), exceptions = record(actual.tableExceptions)
    const saved = source?.nativeMatches === true ? record(array(authored.rows)[index]) : undefined
    const direct = saved ? spacing(saved.cellSpacing) : nativeSpacing(actual, record(rawRows[index]))
    const fallback = saved ? spacing(saved.defaultCellSpacing) : nativeSpacing(exceptions)
    if (direct !== undefined) row.cellSpacing = direct
    if (fallback !== undefined) row.defaultCellSpacing = fallback
    // Older authored snapshots do not carry row defaults. Keep the native
    // exception in that case, independently of direct tcMar overrides.
    const authoredMargins = saved?.cellMargin
    const rawMargin = record(authoredMargins ?? exceptions.cellMarginTwips)
    const rowMargin = margin(rawMargin, authoredMargins == null)!
    const explicit = sides.filter(side => rawMargin[authoredMargins == null ? `${side}Twips` : side] != null)
    if (explicit.length) row.cellMargin = Object.fromEntries(explicit.map(side => [side, rowMargin[side]]))
    const edges = saved ? saved.borderDefaults : exceptions.borders
    if (edges != null) row.borderDefaults = borders(edges, true, true)
    const defaults = Object.fromEntries(borderSides.flatMap(side => {
      const value = row.borderDefaults?.[side]
      return value ? [[side, borderBaseline(value)]] : []
    }))
    const exceptionSource = propertySource(exceptions.nativeProperties, { tblCellSpacing: fallback ?? null, tblBorders: defaults,
      tblCellMar: row.cellMargin ? sides.map(side => row.cellMargin?.[side] ?? null) : null })
    if (row.style) delete row.style.nativeTableExceptions
    if (exceptionSource) row.style = { ...row.style, nativeTableExceptions: exceptionSource }
    const nativeSource = propertySource(actual.nativeProperties,
      { tblCellSpacing: direct ?? null, trHeight: [values.height ?? null, values.heightRule], cantSplit: values.allowSplit, tblHeader: index < (table.headerRowCount ?? 0) })
    if (nativeSource) row.style = { ...row.style, nativeProperties: nativeSource }
  })
  for (const owner of grid.anchors) {
    // Incoming native text is authoritative even when native geometry still
    // matches. Never resurrect an old continuation from the authored sidecar.
    delete owner.cell.style.nativeContinuations
    delete owner.cell.style.nativeContinuationContent
    const width = effectiveWidths.slice(owner.column, owner.column + owner.colSpan).reduce((sum, width) => sum + twips(width), 0)
    const nativeSource = propertySource(nativeCellSources.get(`${owner.row}:${owner.column}`)?.nativeProperties, cellBaseline(table, owner.cell, width))
    if (nativeSource) owner.cell.style.nativeProperties = nativeSource
    horizontalMergeProvenance(owner.cell, rows[owner.row]!.id, nativeSource)
  }
  for (const source of indexed.filter(source => source.continuation)) {
    if (source.column === undefined) throw new RangeError('原生跨行续格缺少逻辑列')
    const owner = grid.cellAt(source.row, source.column)
    if (!owner || owner.row >= source.row || owner.column !== source.column || owner.colSpan !== source.colSpan) throw new RangeError('原生跨行续格没有匹配锚点')
    const width = effectiveWidths.slice(owner.column, owner.column + owner.colSpan).reduce((sum, width) => sum + twips(width), 0)
    const physical = nativeCellSources.get(`${source.row}:${source.column}`)
    const nativeSource = propertySource(physical?.nativeProperties, cellBaseline(table, owner.cell, width))
    if (nativeSource) {
      // The writer compares the merged owner against baseline until this row
      // becomes independent. Its own tcPr has a different initial state.
      const style = cellStyle(source.details.style, physical)
      validateStyle(style, false)
      nativeSource.physicalBaseline = cellBaseline(table, { ...owner.cell, style }, width)
    }
    horizontalMergeProvenance(owner.cell, rows[source.row]!.id, nativeSource)
    if (nativeSource) owner.cell.style.nativeContinuations = { ...record(owner.cell.style.nativeContinuations), [source.row - owner.row]: {
      ...nativeSource, ownerCellId: owner.cell.id, rowId: rows[source.row]!.id, colSpan: owner.colSpan,
    } }
    const children = array(source.cell.children)
    const independentContent = text(source.cell.content).length > 0 || children.length > 1 || children.some(child => {
      const raw = record(child), details = record(raw.details)
      return !['text', 'paragraph'].includes(text(raw.type)) || text(raw.content).length > 0 || array(raw.children).length > 0
        || details.nativeContentControlAnchor === true || details.documentTextFields !== undefined
        || details.nativeFieldSource !== undefined || details.tableRowTextRevisions !== undefined
        || details.officeParagraphFormatRevision !== undefined || Object.keys(record(details.numbering)).length > 0
        || array(details.inlines).some(inline => {
          const run = record(inline)
          return text(run.text).length > 0 || run.documentImageRef !== undefined || run.documentShapeRef !== undefined || run.documentChartRef !== undefined
        })
    })
    if (independentContent) {
      const property = nativeCellSources.get(`${source.row}:${source.column}`)
      const continuationId = id(source.cell.id, `${owner.cell.id}-continued-${source.row - owner.row}`)
      owner.cell.style.nativeContinuationContent = { ...owner.cell.style.nativeContinuationContent, [source.row - owner.row]: {
        version: 1, ownerCellId: owner.cell.id, rowId: rows[source.row]!.id, colSpan: owner.colSpan,
        blocks: cellBlocks(source.cell, continuationId, property, normalizeBlock), source: source.cell,
      } }
    }
  }
  for (const owner of grid.anchors) {
    const { cell } = owner
    assertDocumentTableContinuationRows(table, cell, owner.row)
    if (!cell.mergeOrigin || !cell.style.nativeContinuations) continue
    // The local writer emits a format-required empty paragraph for each
    // covered row. Those placeholders do not own the local merged paragraphs.
    // The table signature covers properties, not content, so require both
    // synthetic markers and the absence of independent continuation bodies.
    const generated = source?.nativeMatches === true && !cell.style.nativeContinuationContent
      && Object.keys(record(cell.style.nativeContinuations)).length === owner.rowSpan - 1
      && cell.mergeOrigin.version === 1 && Array.isArray(cell.mergeOrigin.rows)
      && cell.mergeOrigin.rows.length === owner.rowSpan && cell.mergeOrigin.rows.every((_id, offset) =>
        !offset || nativeCellSources.get(`${owner.row + offset}:${owner.column}`)?.syntheticTail === true)
    if (generated) {
      const mapping = cell.style.nativeContinuations
      delete cell.style.nativeContinuations
      if (documentTableAppearanceSlots(grid, owner)) continue
      cell.style.nativeContinuations = mapping
    }
    // Keep foreign continuations as the sole live source and retain the
    // incompatible local partition as inert provenance for future recovery.
    cell.style.staleMergeOrigin = cell.mergeOrigin
    delete cell.mergeOrigin
  }
  return table
}
