import { createCell, defaultCellStyle, type CellRange, type CellStyle, type SpreadsheetSheet } from '../../domain/model.ts'
import { parseSheetCellText } from '../../domain/sheet-cell-value.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { cellKey, parseCellKey, sheetViewCellAt, type ExcelCellView, type ExcelSheetView } from '../../services/excelViewAdapter.ts'
import type { GridRange } from '../../rendering/spreadsheet/layout.ts'
import { applySheetViewMergeCommand,
  iterateSheetMergePlan, iterateApplySheetMergePlan, type SheetMergePlan } from './sheet-merge-command.ts'
import { assertNativeSheetOperation } from '../sheet-protection/sheet-native-capabilities.ts'
import { assertSheetCommandRanges, assertSheetRangesEditable, sheetRangeContainsCell, sheetRangesIntersect, subtractSheetCommandRange } from './sheet-range-command.ts'
import { classifySheetNumberFormat, formatSheetValue, SHEET_NUMBER_FORMATS, type SheetNumberFormat } from './sheet-number-format.ts'
import { assertConditionalFormatPainterSource, captureConditionalFormatPainterSource, createConditionalFormatPainterPlan,
  iterateConditionalFormatPainterPlan, type SheetConditionalFormatPainterSource } from './sheet-format-painter-conditional.ts'
import { resolveSheetCellStyle, type SheetStyleContext } from './sheet-style-inheritance.ts'
import { assertSheetStyleRegion, captureSheetStyleRegion, explicitSheetCellStyle, sheetStyleRegionCellStyle,
  type SheetStyleRegionSnapshot } from './sheet-style-region.ts'
import { clearSheetCellRichTextFonts } from './sheet-cell-rich-text-style.ts'
import { assertSheetRangeWork, drainSheetRangePlan, sheetRangePositions } from './sheet-range-execution.ts'

/** The existing synchronous editor budget includes expanded brush and merge targets. */
export const MAXIMUM_FORMAT_PAINTER_CELLS = 100_000
/** Stored cells stay sparse; resolved axis/default sources describe all blank-cell formatting. */
export interface SheetFormatPainterSource {
  readonly range: CellRange
  readonly styles: Readonly<Record<string, CellStyle>>
  readonly inheritedStyles?: SheetStyleRegionSnapshot
  readonly merges: readonly CellRange[]
  readonly conditional?: SheetConditionalFormatPainterSource
}
export interface SheetFormatPainterCanvasState {
  mode: 'once' | 'continuous'
  sourceSheetId: string
  sourceRange: GridRange
}
export interface SheetFormatPainterPlan {
  ranges: CellRange[]
  mergeRanges: CellRange[]
  mergePlan: SheetMergePlan
  permissionRanges: CellRange[]
}
export interface SheetFormatPainterResult {
  applied: boolean
  changed: boolean
  contentChanged: boolean
  requiresConfirmation: boolean
  discardedContentCount: number
  ranges: CellRange[]
  added: CellRange[]
  removed: CellRange[]
}
export interface SheetFormatPainterOptions { mergeConfirmed?: boolean; userId?: string; date1904?: boolean; region?: string; styleContext?: SheetStyleContext }

function normalizedStyle(style?: CellStyle): CellStyle {
  const defaults = defaultCellStyle()
  return { ...style, font: { ...defaults.font, ...style?.font, script: style?.font?.script ?? 'baseline' }, fill: style?.fill ?? defaults.fill,
    horizontal: style?.horizontal ?? defaults.horizontal, vertical: style?.vertical ?? defaults.vertical,
    wrap: style?.wrap ?? false, wrapStrategy: style?.wrapStrategy ?? (style?.wrap ? 'wrap' : 'overflow'),
    numberFormat: style?.numberFormat ?? defaults.numberFormat, border: style?.border ?? {},
    rotation: style?.rotation === 255 ? 0 : style?.rotation ?? 0,
    rotationVertical: style?.rotationVertical === true || style?.rotation === 255,
    indent: style?.indent ?? 0, shrinkToFit: style?.shrinkToFit ?? false,
    metadata: style?.metadata && Object.keys(style.metadata).length ? style.metadata : undefined }
}
function viewStyle(cell?: ExcelCellView): CellStyle {
  const defaults = defaultCellStyle()
  return normalizedStyle({ font: { ...defaults.font, family: cell?.fontFamily ?? defaults.font.family,
    size: cell?.fontSize ?? defaults.font.size, bold: cell?.bold ?? false, italic: cell?.italic ?? false,
    underline: cell?.underline ?? false, strike: cell?.strike ?? false, color: cell?.color ?? null, script: cell?.fontScript ?? 'baseline' },
    fill: cell?.background ?? null, patternFill: cell?.patternFill, horizontal: cell?.align ?? defaults.horizontal, vertical: cell?.vertical ?? defaults.vertical,
    wrap: cell?.wrap ?? false, wrapStrategy: cell?.wrapStrategy, numberFormat: cell?.rawNumberFormat
      ?? (cell?.numberFormat ? SHEET_NUMBER_FORMATS[cell.numberFormat] : 'General'),
    border: cell?.border, rotation: cell?.rotation, rotationVertical: cell?.rotationVertical,
    indent: cell?.indent, shrinkToFit: cell?.shrinkToFit, metadata: cell?.styleMetadata ?? undefined })
}
function stableStyle(style: CellStyle): string {
  return JSON.stringify(normalizedStyle(style), (_key, value: unknown) => value && typeof value === 'object' && !Array.isArray(value)
    ? Object.fromEntries(Object.entries(value).sort(([left], [right]) => left.localeCompare(right))) : value)
}
const DEFAULT_STYLE = normalizedStyle()
const DEFAULT_STYLE_KEY = stableStyle(DEFAULT_STYLE)

function freezeSource(source: SheetFormatPainterSource): SheetFormatPainterSource {
  const freeze = (value: unknown): void => {
    if (!value || typeof value !== 'object' || Object.isFrozen(value)) return
    for (const nested of Object.values(value)) freeze(nested)
    Object.freeze(value)
  }
  freeze(source)
  return source
}
function expandedSourceRange(range: CellRange, merges: readonly CellRange[]): CellRange {
  assertSheetCommandRanges([range, ...merges])
  let result = { ...range }, changed = true
  while (changed) {
    changed = false
    for (const merge of merges) {
      if (!sheetRangesIntersect(result, merge)) continue
      const expanded = { startRow: Math.min(result.startRow, merge.startRow), startCol: Math.min(result.startCol, merge.startCol),
        endRow: Math.max(result.endRow, merge.endRow), endCol: Math.max(result.endCol, merge.endCol) }
      if (expanded.startRow !== result.startRow || expanded.startCol !== result.startCol || expanded.endRow !== result.endRow || expanded.endCol !== result.endCol) {
        result = expanded
        changed = true
      }
    }
  }
  return result
}
function collectSource(range: CellRange, merges: readonly CellRange[], cells: Iterable<{ row: number; col: number; style: CellStyle }>,
  conditional?: SheetConditionalFormatPainterSource, inheritedStyles?: SheetStyleRegionSnapshot): SheetFormatPainterSource {
  const expanded = expandedSourceRange(range, merges), styles: Record<string, CellStyle> = {}
  for (const cell of cells) {
    if (!sheetRangeContainsCell(expanded, cell.row, cell.col)) continue
    const style = normalizedStyle(cell.style)
    const row = cell.row - expanded.startRow, col = cell.col - expanded.startCol
    const inherited = inheritedStyles ? stableStyle(sheetStyleRegionCellStyle(inheritedStyles, row, col)) : DEFAULT_STYLE_KEY
    if (stableStyle(style) !== inherited) styles[`${row}:${col}`] = cloneModel(style)
  }
  return freezeSource({ range: expanded, styles, ...(inheritedStyles ? { inheritedStyles } : {}),
    merges: merges.filter(merge => sheetRangesIntersect(expanded, merge)).map(merge => ({ ...merge })), ...(conditional ? { conditional } : {}) })
}
export function captureSheetFormatPainterSource(sheet: SpreadsheetSheet, range: CellRange, userId = 'local-user', context: SheetStyleContext = {}): SheetFormatPainterSource {
  assertNativeSheetOperation(sheet, 'formatCells')
  const expanded = expandedSourceRange(range, sheet.mergedRanges)
  assertSheetRangesEditable(sheet, [expanded], userId)
  return collectSource(expanded, sheet.mergedRanges, Object.values(sheet.cells).filter(cell => sheetRangeContainsCell(expanded, cell.row, cell.col))
    .map(cell => ({ row: cell.row, col: cell.col, style: resolveSheetCellStyle(sheet, cell.row, cell.col, cell, context) })),
    captureConditionalFormatPainterSource(sheet.id, sheet.conditionalFormats, expanded),
    captureSheetStyleRegion(sheet, { start: expanded.startRow, end: expanded.endRow }, { start: expanded.startCol, end: expanded.endCol }, context))
}
function viewMerges(sheet: ExcelSheetView): CellRange[] {
  return (sheet.merges ?? []).map(value => {
    const [start, end] = value.split(':'), first = parseCellKey(start ?? ''), last = parseCellKey(end ?? start ?? '')
    if (!first || !last) throw new RangeError('合并区域坐标无效。')
    return { startRow: first.row, startCol: first.col, endRow: last.row, endCol: last.col }
  })
}
export function captureSheetViewFormatPainterSource(sheet: ExcelSheetView, range: CellRange, userId = 'local-user'): SheetFormatPainterSource {
  assertNativeSheetOperation(sheet, 'formatCells')
  const merges = viewMerges(sheet), expanded = expandedSourceRange(range, merges)
  assertSheetRangesEditable(sheet, [expanded], userId)
  const cells = Object.keys(sheet.cells).flatMap(key => {
    const position = parseCellKey(key)
    return position && sheetRangeContainsCell(expanded, position.row, position.col)
      ? [{ ...position, style: viewStyle(sheetViewCellAt(sheet, position.row, position.col)) }] : []
  })
  return collectSource(expanded, merges, cells, captureConditionalFormatPainterSource(sheet.id, sheet.conditionalFormats, expanded),
    captureSheetStyleRegion(sheet, { start: expanded.startRow, end: expanded.endRow }, { start: expanded.startCol, end: expanded.endCol },
      { defaultStyle: sheet.workbookDefaultStyle, styles: sheet.styles }))
}
function assertJsonStyle(value: unknown, ancestors = new Set<object>()): void {
  if (value === undefined || value === null || typeof value === 'string' || typeof value === 'boolean' || typeof value === 'number' && Number.isFinite(value)) return
  if (typeof value !== 'object' || ancestors.has(value)) throw new TypeError('格式刷源样式必须是无循环的 JSON 数据。')
  const prototype = Object.getPrototypeOf(value)
  if (!Array.isArray(value) && prototype !== Object.prototype && prototype !== null) throw new TypeError('格式刷源样式必须是 JSON 数据。')
  ancestors.add(value)
  for (const nested of Object.values(value)) assertJsonStyle(nested, ancestors)
  ancestors.delete(value)
}
export function assertSheetFormatPainterSource(source: SheetFormatPainterSource): void {
  if (!source || !source.styles || typeof source.styles !== 'object' || Array.isArray(source.styles) || !Array.isArray(source.merges)) throw new TypeError('格式刷源快照无效。')
  assertSheetCommandRanges([source.range, ...source.merges])
  if (source.conditional) { assertConditionalFormatPainterSource(source.conditional); assertJsonStyle(source.conditional) }
  const height = source.range.endRow - source.range.startRow + 1, width = source.range.endCol - source.range.startCol + 1
  if (source.inheritedStyles !== undefined) { assertSheetStyleRegion(source.inheritedStyles, height, width); assertJsonStyle(source.inheritedStyles) }
  for (const [key, style] of Object.entries(source.styles)) {
    const coordinate = /^(0|[1-9]\d*):(0|[1-9]\d*)$/.exec(key)
    if (!coordinate || !Number.isSafeInteger(Number(coordinate[1])) || !Number.isSafeInteger(Number(coordinate[2]))
      || Number(coordinate[1]) >= height || Number(coordinate[2]) >= width) throw new RangeError('格式刷样式坐标必须位于源采样范围内。')
    const record = (value: unknown) => !!value && typeof value === 'object' && !Array.isArray(value)
    const optionalBoolean = (value: unknown) => value === undefined || typeof value === 'boolean'
    const color = (value: unknown) => value === null || typeof value === 'string'
    if (!record(style) || !record(style.font) || typeof style.font.family !== 'string' || !style.font.family.trim()
      || !Number.isFinite(style.font.size) || style.font.size <= 0
      || style.font.script !== undefined && !['baseline', 'superscript', 'subscript'].includes(style.font.script)
      || [style.font.bold, style.font.italic, style.font.underline, style.font.strike, style.wrap].some(value => typeof value !== 'boolean')
      || !color(style.font.color) || !color(style.fill) || typeof style.numberFormat !== 'string'
      || !['general', 'left', 'center', 'right', 'justify'].includes(style.horizontal)
      || !['top', 'middle', 'bottom'].includes(style.vertical)
      || style.wrapStrategy !== undefined && !['overflow', 'wrap', 'clip'].includes(style.wrapStrategy)
      || style.rotation !== undefined && !Number.isFinite(style.rotation)
      || style.indent !== undefined && (!Number.isFinite(style.indent) || style.indent < 0)
      || !optionalBoolean(style.rotationVertical) || !optionalBoolean(style.shrinkToFit)
      || style.border !== undefined && !record(style.border) || style.metadata !== undefined && !record(style.metadata)) {
      throw new TypeError('格式刷源样式无效。')
    }
    // JSON snapshots can be Vue proxies; validate their data before any merge changes content.
    assertJsonStyle(style)
  }
  for (const merge of source.merges) if (!sheetRangeContainsCell(source.range, merge.startRow, merge.startCol) || !sheetRangeContainsCell(source.range, merge.endRow, merge.endCol)) {
    throw new RangeError('源合并区域必须位于格式刷采样范围内。')
  }
}
export function cloneSheetFormatPainterSource(source: SheetFormatPainterSource): SheetFormatPainterSource {
  assertSheetFormatPainterSource(source)
  return freezeSource(cloneModel(source))
}
function* checkCost(ranges: readonly CellRange[]): Generator<number> {
  const covered: CellRange[] = []
  let work = 0, cells = 0
  for (const range of ranges) {
    let remaining = [{ ...range }]
    for (const previous of covered) {
      const next: CellRange[] = []
      for (const part of remaining) {
        next.push(...subtractSheetCommandRange(part, previous))
        assertSheetRangeWork(next.length, MAXIMUM_FORMAT_PAINTER_CELLS, '格式刷范围片段超出当前同步预算。', 'entries')
        if (++work % 512 === 0) yield work
      }
      remaining = next
      if (!remaining.length) break
    }
    for (const part of remaining) {
      cells += (part.endRow - part.startRow + 1) * (part.endCol - part.startCol + 1)
      assertSheetRangeWork(cells, MAXIMUM_FORMAT_PAINTER_CELLS, `格式刷当前最多同步处理 ${MAXIMUM_FORMAT_PAINTER_CELLS.toLocaleString()} 个单元格，请使用异步格式刷。`)
      covered.push(part)
      assertSheetRangeWork(covered.length, MAXIMUM_FORMAT_PAINTER_CELLS, '格式刷范围片段超出当前同步预算。', 'entries')
      if (++work % 512 === 0) yield work
    }
  }
}
const MERGE_ACTION = { kind: 'merge', mode: 'all', defaultMerge: true, isForceMerge: true } as const
/** Geometry-only host preflight never expands the selected cells on the main thread. */
export function sheetFormatPainterTargetRanges(source: Pick<SheetFormatPainterSource, 'range'>, targets: readonly CellRange[]): CellRange[] {
  assertSheetCommandRanges([source.range])
  assertSheetCommandRanges(targets)
  const height = source.range.endRow - source.range.startRow + 1, width = source.range.endCol - source.range.startCol + 1
  const ranges = targets.map(target => target.startRow === target.endRow && target.startCol === target.endCol
    ? { ...target, endRow: target.startRow + height - 1, endCol: target.startCol + width - 1 } : { ...target })
  assertSheetCommandRanges(ranges)
  return ranges
}
export function sheetFormatPainterTaskWork(source: SheetFormatPainterSource, targets: readonly CellRange[], merges: readonly CellRange[] = []): { visitedCells: number; maxNewCells: number } {
  const ranges = sheetFormatPainterTargetRanges(source, targets)
  const height = source.range.endRow - source.range.startRow + 1, width = source.range.endCol - source.range.startCol + 1
  const mergeBounds: CellRange[] = source.merges.length ? ranges.map(range => ({ ...range,
    endRow: range.startRow + Math.max(1, Math.floor((range.endRow - range.startRow + 1) / height)) * height - 1,
    endCol: range.startCol + Math.max(1, Math.floor((range.endCol - range.startCol + 1) / width)) * width - 1 })) : []
  const affected = [...ranges, ...mergeBounds, ...merges.filter(merge => mergeBounds.some(range => sheetRangesIntersect(merge, range)))]
  const area = affected.reduce((sum, range) => sum + (range.endRow - range.startRow + 1) * (range.endCol - range.startCol + 1), 0)
  if (!Number.isSafeInteger(area) || area > 0xffff_ffff) throw new RangeError('格式刷范围超过当前任务的坐标和内存预算。')
  return { visitedCells: area, maxNewCells: area }
}
/** Single cells expand to source size; other ranges retain their size and tile complete source merge blocks. */
export function createSheetFormatPainterPlan(merges: readonly CellRange[], source: SheetFormatPainterSource, targets: readonly CellRange[]): SheetFormatPainterPlan {
  return drainSheetRangePlan(iterateSheetFormatPainterPlan(merges, source, targets))
}
export function* iterateSheetFormatPainterPlan(merges: readonly CellRange[], source: SheetFormatPainterSource, targets: readonly CellRange[]): Generator<number, SheetFormatPainterPlan> {
  assertSheetFormatPainterSource(source)
  const ranges = sheetFormatPainterTargetRanges(source, targets)
  const height = source.range.endRow - source.range.startRow + 1, width = source.range.endCol - source.range.startCol + 1
  yield* checkCost(ranges)
  const mergeRanges: CellRange[] = []
  let work = 0
  for (const target of ranges) {
    const rowRepeats = Math.max(1, Math.floor((target.endRow - target.startRow + 1) / height))
    const colRepeats = Math.max(1, Math.floor((target.endCol - target.startCol + 1) / width))
    for (const merge of source.merges) for (let row = 0; row < rowRepeats; row++) for (let col = 0; col < colRepeats; col++) {
      mergeRanges.push({
      startRow: target.startRow + row * height + merge.startRow - source.range.startRow,
      endRow: target.startRow + row * height + merge.endRow - source.range.startRow,
      startCol: target.startCol + col * width + merge.startCol - source.range.startCol,
      endCol: target.startCol + col * width + merge.endCol - source.range.startCol,
      })
      assertSheetRangeWork(mergeRanges.length, MAXIMUM_FORMAT_PAINTER_CELLS, '格式刷合并片段超出当前同步预算。', 'entries')
      if (++work % 512 === 0) yield work
    }
  }
  assertSheetCommandRanges(mergeRanges)
  yield* checkCost([...ranges, ...mergeRanges])
  const mergePlan = yield* iterateSheetMergePlan(merges, mergeRanges, MERGE_ACTION)
  // Replacing an existing merge can restore cells well outside the painted rectangle.
  yield* checkCost([...ranges, ...mergePlan.permissionRanges])
  return { ranges, mergeRanges, mergePlan, permissionRanges: [...ranges, ...mergePlan.permissionRanges] }
}
function sourceStyle(source: SheetFormatPainterSource, target: CellRange, row: number, col: number): CellStyle {
  const height = source.range.endRow - source.range.startRow + 1, width = source.range.endCol - source.range.startCol + 1
  const sourceRow = (row - target.startRow) % height, sourceCol = (col - target.startCol) % width
  return source.styles[`${sourceRow}:${sourceCol}`]
    ?? (source.inheritedStyles ? sheetStyleRegionCellStyle(source.inheritedStyles, sourceRow, sourceCol) : DEFAULT_STYLE)
}
function styleAssignments(source: SheetFormatPainterSource, ranges: readonly CellRange[]): Map<number, { row: number; col: number; style: CellStyle }> {
  const assignments = new Map<number, { row: number; col: number; style: CellStyle }>()
  // A later explicit target owns overlapping cells; each physical cell is mutated once.
  for (const target of ranges) for (let row = target.startRow; row <= target.endRow; row++) for (let col = target.startCol; col <= target.endCol; col++) {
    assignments.set(row * 16_384 + col, { row, col, style: sourceStyle(source, target, row, col) })
  }
  return assignments
}
export function previewSheetFormatPainterCommand(sheet: SpreadsheetSheet, source: SheetFormatPainterSource, targets: readonly CellRange[], options: SheetFormatPainterOptions = {}): SheetFormatPainterResult {
  return drainSheetRangePlan(iterateSheetFormatPainterCommand(sheet, source, targets, options, true))
}
export function applySheetFormatPainterCommand(sheet: SpreadsheetSheet, source: SheetFormatPainterSource, targets: readonly CellRange[], options: SheetFormatPainterOptions = {}): SheetFormatPainterResult {
  return drainSheetRangePlan(iterateSheetFormatPainterCommand(sheet, source, targets, options))
}
/** One canonical brush planner supports synchronous small edits and bounded
 * Worker execution. Large edits never retain a second per-cell style map. */
export function* iterateSheetFormatPainterCommand(sheet: SpreadsheetSheet, source: SheetFormatPainterSource, targets: readonly CellRange[],
  options: SheetFormatPainterOptions = {}, previewOnly = false, preparedPlan?: SheetFormatPainterPlan): Generator<number, SheetFormatPainterResult> {
  assertNativeSheetOperation(sheet, 'formatCells')
  const plan = preparedPlan ?? (yield* iterateSheetFormatPainterPlan(sheet.mergedRanges, source, targets))
  assertSheetRangesEditable(sheet, plan.permissionRanges, options.userId ?? 'local-user')
  const previewMerge = yield* iterateApplySheetMergePlan(sheet, plan.mergePlan, { ...MERGE_ACTION, defaultMerge: options.mergeConfirmed ?? false }, options.userId ?? 'local-user', true)
  const preview: SheetFormatPainterResult = { applied: false, changed: false, contentChanged: false, requiresConfirmation: previewMerge.requiresConfirmation,
    discardedContentCount: previewMerge.discardedContentCount, ranges: plan.ranges, added: plan.mergePlan.added, removed: plan.mergePlan.removed }
  if (previewOnly || preview.requiresConfirmation || !preview.ranges.length) return preview
  const conditional = yield* iterateConditionalFormatPainterPlan(sheet.id, sheet.conditionalFormats, source.conditional, source.range, preview.ranges)
  const merge = yield* iterateApplySheetMergePlan(sheet, plan.mergePlan, MERGE_ACTION, options.userId ?? 'local-user')
  let changed = merge.changed || conditional.changed
  let work = 0, newCells = 0
  const visited = new Set<number>(), styleKeys = new WeakMap<CellStyle, string>()
  // Later selection entries own the tiling phase in an overlap, as the
  // synchronous assignment map did. Mutate each physical cell once.
  for (let targetIndex = plan.ranges.length - 1; targetIndex >= 0; targetIndex--) {
    const target = plan.ranges[targetIndex]!, rows: number[] = [], columns: number[] = []
    for (let row = target.startRow; row <= target.endRow; row++) { rows.push(row); if (++work % 512 === 0) yield work }
    for (let col = target.startCol; col <= target.endCol; col++) { columns.push(col); if (++work % 512 === 0) yield work }
    const height = source.range.endRow - source.range.startRow + 1, width = source.range.endCol - source.range.startCol + 1
    for (const { row, col } of sheetRangePositions(rows, columns, { sourceRows: height, sourceColumns: width, direction: 'copy' })) {
      const identity = row * 16_384 + col
      if (++work % 512 === 0) yield work
      if (visited.has(identity)) continue
      visited.add(identity)
      const style = sourceStyle(source, target, row, col)
      let styleKey = styleKeys.get(style)
      if (styleKey === undefined) { styleKey = stableStyle(style); styleKeys.set(style, styleKey) }
      const key = `${row}:${col}`, current = sheet.cells[key]
      const rich = clearSheetCellRichTextFonts(current?.richText)
      if (stableStyle(resolveSheetCellStyle(sheet, row, col, current, options.styleContext)) === styleKey && !rich.changed) continue
      if (!current) assertSheetRangeWork(++newCells, MAXIMUM_FORMAT_PAINTER_CELLS, '格式刷新增单元格超过当前同步预算。', 'entries')
      const cell = current ?? createCell(row, col)
      cell.style = explicitSheetCellStyle(style)
      cell.richText = rich.runs ?? undefined
      cell.authoredStyle = cloneModel(cell.style)
      delete cell.themeStyle
      delete cell.authoredStyleReference; delete cell.clearedStyleProperties
      // Reformat destination raw/cache values; source values and formula caches are never sampled.
      if (cell.formula === null || cell.value !== null) cell.display = formatSheetValue(cell.value, style.numberFormat, options.date1904, options.region) ?? cell.display
      sheet.cells[key] = cell
      sheet.rowCount = Math.max(sheet.rowCount ?? 0, row + 1)
      sheet.columnCount = Math.max(sheet.columnCount ?? 0, col + 1)
      changed = true
    }
  }
  if (conditional.changed) sheet.conditionalFormats = conditional.rules
  return { ...preview, applied: true, changed, contentChanged: merge.changed }
}
function withViewStyle(current: ExcelCellView | undefined, style: CellStyle, options: SheetFormatPainterOptions): ExcelCellView {
  const cell = current ?? { value: '', rawValue: null }, classification = classifySheetNumberFormat(style.numberFormat)
  const next: ExcelCellView = { ...cell, fontFamily: style.font.family, fontSize: style.font.size, fontScript: style.font.script ?? 'baseline',
    authoredStyle: explicitSheetCellStyle(style), themeStyle: null, authoredStyleReference: null, clearedStyleProperties: null,
    bold: style.font.bold, italic: style.font.italic, underline: style.font.underline, strike: style.font.strike,
    color: style.font.color, background: style.fill, patternFill: style.patternFill ?? null, align: style.horizontal, vertical: style.vertical,
    wrap: style.wrap, wrapStrategy: style.wrapStrategy ?? (style.wrap ? 'wrap' : 'overflow'),
    rawNumberFormat: style.numberFormat, numberFormat: classification === 'custom' ? undefined : classification as SheetNumberFormat,
    border: cloneModel(style.border ?? {}), rotation: style.rotation ?? 0, rotationVertical: style.rotationVertical ?? false,
    indent: style.indent ?? 0, shrinkToFit: style.shrinkToFit ?? false,
    styleMetadata: style.metadata ? cloneModel(style.metadata) : null }
  if (viewStyle(cell).numberFormat !== style.numberFormat) {
    const raw = cell.rawValue !== undefined ? cell.rawValue : parseSheetCellText(cell.formula ? cell.cachedValue ?? cell.displayValue ?? '' : cell.value,
      cell.formula ? cell.cachedDataType ?? undefined : cell.dataType)
    if (!cell.formula || raw !== null) {
      const display = formatSheetValue(raw, style.numberFormat, options.date1904, options.region)
      if (display !== undefined) { next.displayValue = display; if (cell.formula) next.cachedValue = display }
    }
  }
  return next
}
export function applySheetViewFormatPainterCommand(sheet: ExcelSheetView, source: SheetFormatPainterSource, targets: readonly CellRange[], options: SheetFormatPainterOptions = {}): SheetFormatPainterResult {
  assertNativeSheetOperation(sheet, 'formatCells')
  const plan = createSheetFormatPainterPlan(viewMerges(sheet), source, targets)
  assertSheetRangesEditable(sheet, plan.permissionRanges, options.userId ?? 'local-user')
  const candidate: ExcelSheetView = { ...sheet, cells: { ...sheet.cells }, merges: [...(sheet.merges ?? [])] }
  const conditional = createConditionalFormatPainterPlan(sheet.id, sheet.conditionalFormats, source.conditional, source.range, plan.ranges)
  const merge = applySheetViewMergeCommand(candidate, plan.mergeRanges, { ...MERGE_ACTION, defaultMerge: options.mergeConfirmed ?? false }, options.userId ?? 'local-user')
  const result: SheetFormatPainterResult = { applied: false, changed: false, contentChanged: false,
    requiresConfirmation: merge.requiresConfirmation, discardedContentCount: merge.discardedContentCount,
    ranges: plan.ranges, added: merge.added, removed: merge.removed }
  if (merge.requiresConfirmation || !plan.ranges.length) return result
  let changed = merge.changed || conditional.changed
  for (const { row, col, style } of styleAssignments(source, plan.ranges).values()) {
    const key = cellKey(row, col), current = sheetViewCellAt(candidate, row, col)
    const rich = clearSheetCellRichTextFonts(current?.richText)
    if (stableStyle(viewStyle(current)) === stableStyle(style) && !rich.changed) continue
    candidate.cells[key] = { ...withViewStyle(current, style, { ...options, date1904: options.date1904 ?? sheet.date1904 }),
      richText: rich.runs }
    candidate.rowCount = Math.max(candidate.rowCount, row + 1)
    candidate.columnCount = Math.max(candidate.columnCount, col + 1)
    changed = true
  }
  if (changed) { sheet.cells = candidate.cells; sheet.merges = candidate.merges; sheet.rowCount = candidate.rowCount; sheet.columnCount = candidate.columnCount }
  if (conditional.changed) sheet.conditionalFormats = conditional.rules
  return { ...result, applied: true, changed, contentChanged: merge.changed }
}

/** Compatibility for the earlier view helper; new callers use the shared model/view commands. */
export interface FormatPainterSource { range: GridRange; cells: readonly (readonly (ExcelCellView | undefined)[])[] }
export interface FormatPainterPatch { row: number; column: number; cell: ExcelCellView }
export function createFormatPainterPatches(source: FormatPainterSource, targets: readonly GridRange[], targetCells: Readonly<Record<string, ExcelCellView | undefined>>, address: (row: number, column: number) => string): FormatPainterPatch[] {
  const range = { startRow: source.range.startRow, endRow: source.range.endRow, startCol: source.range.startColumn, endCol: source.range.endColumn }
  const cells = source.cells.flatMap((row, rowIndex) => row.flatMap((cell, colIndex) => cell ? [{ row: range.startRow + rowIndex, col: range.startCol + colIndex, style: viewStyle(cell) }] : []))
  const snapshot = collectSource(range, [], cells), plan = createSheetFormatPainterPlan([], snapshot, targets.map(target => ({ startRow: target.startRow, endRow: target.endRow, startCol: target.startColumn, endCol: target.endColumn })))
  return [...styleAssignments(snapshot, plan.ranges).values()].map(({ row, col, style }) => ({ row, column: col, cell: withViewStyle(targetCells[address(row, col)], style, {}) }))
}
