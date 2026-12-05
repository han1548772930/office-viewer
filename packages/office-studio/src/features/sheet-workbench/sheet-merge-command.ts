import { createCell, defaultCellStyle, type CellRange, type CellStyle, type SpreadsheetCell, type SpreadsheetSheet } from '../../domain/model.ts'
import { cellKey, parseCellKey, type ExcelCellView, type ExcelSheetView } from '../../services/excelViewAdapter.ts'
import { inferSheetCellValueType } from '../../domain/sheet-cell-value.ts'
import { SHEET_NUMBER_FORMATS } from './sheet-number-format.ts'
import { clearSheetViewCellContent, clearSpreadsheetCellContent } from './sheet-clear-command.ts'
import { assertFormulaSpillMerge } from './sheet-formula-spill-protection.ts'
import { assertSheetCommandRanges, assertSheetRangesEditable, partitionSheetCommandCells, sheetRangesIntersect,
  iteratePartitionSheetCommandCells, iterateSheetCommandRangeIndex, sheetCommandRangeIndexIntersections,
  type SheetRangeCommandInput } from './sheet-range-command.ts'
import { drainSheetRangePlan } from './sheet-range-execution.ts'

export const SHEET_MERGE_COMMANDS = Object.freeze({
  merge: 'sheet.command.merge', all: 'sheet.command.merge-all', horizontal: 'sheet.command.merge-horizontal',
  vertical: 'sheet.command.merge-vertical', unmerge: 'sheet.command.unmerge',
})
export const SHEET_MERGE_COMMAND_ALIASES = Object.freeze({
  merge: 'sheet.command.add-worksheet-merge', all: 'sheet.command.add-worksheet-merge-all',
  horizontal: 'sheet.command.add-worksheet-merge-horizontal', vertical: 'sheet.command.add-worksheet-merge-vertical',
  unmerge: 'sheet.command.remove-worksheet-merge', cells: 'sheet.command.merge-cells',
})
export const SHEET_MERGE_COMMAND_IDS: readonly string[] = [...Object.values(SHEET_MERGE_COMMANDS), ...Object.values(SHEET_MERGE_COMMAND_ALIASES)]
export type SheetMergeMode = 'all' | 'horizontal' | 'vertical'
export interface SheetMergeOptions { defaultMerge?: boolean; isForceMerge?: boolean }
export interface SheetMergeCommandInput extends SheetRangeCommandInput, SheetMergeOptions {
  mode?: SheetMergeMode
  value?: SheetMergeMode | number
  expectedRevision?: number
}
export type SheetMergeAction = { kind: 'merge'; mode: SheetMergeMode; defaultMerge: boolean; isForceMerge: boolean } | { kind: 'unmerge' }
export interface SheetMergePlan { added: CellRange[]; removed: CellRange[]; next: CellRange[]; permissionRanges: CellRange[] }
export interface SheetMergeResult {
  changed: boolean
  requiresConfirmation: boolean
  discardedContentCount: number
  added: CellRange[]
  removed: CellRange[]
}
export interface SheetMergeConfirmationRequest {
  requestId: string
  workbookId: string
  sheetId: string
  commandId: string
  baseRevision: number
  discardedContentCount: number
  input: SheetMergeCommandInput
}

export function mergeActionForCommand(id: string, input?: SheetMergeCommandInput | SheetMergeMode): SheetMergeAction | undefined {
  if (id === SHEET_MERGE_COMMANDS.unmerge || id === SHEET_MERGE_COMMAND_ALIASES.unmerge) return { kind: 'unmerge' }
  if (!SHEET_MERGE_COMMAND_IDS.includes(id)) return undefined
  if (input !== undefined && typeof input !== 'string' && (!input || typeof input !== 'object' || Array.isArray(input))) throw new TypeError('合并参数无效。')
  const params = typeof input === 'string' ? { mode: input } : input
  for (const flag of [params?.defaultMerge, params?.isForceMerge]) {
    if (flag !== undefined && typeof flag !== 'boolean') throw new TypeError('合并选项必须是布尔值。')
  }
  const value = params?.mode ?? params?.value
  const mode = id === SHEET_MERGE_COMMANDS.horizontal || id === SHEET_MERGE_COMMAND_ALIASES.horizontal ? 'horizontal'
    : id === SHEET_MERGE_COMMANDS.vertical || id === SHEET_MERGE_COMMAND_ALIASES.vertical ? 'vertical'
      : id === SHEET_MERGE_COMMANDS.all || id === SHEET_MERGE_COMMAND_ALIASES.all ? 'all'
        : value === 0 ? 'vertical' : value === 1 ? 'horizontal' : value ?? 'all'
  if (mode !== 'all' && mode !== 'vertical' && mode !== 'horizontal') throw new TypeError('合并方向无效。')
  return { kind: 'merge', mode, defaultMerge: params?.defaultMerge ?? false, isForceMerge: params?.isForceMerge ?? false }
}
function* iterateMergeRangesForMode(ranges: readonly CellRange[], mode: SheetMergeMode): Generator<number, CellRange[]> {
  const result: CellRange[] = []
  const seen = new Set<string>()
  let work = 0
  for (const range of ranges) {
    if (mode === 'horizontal') {
      if (range.startCol === range.endCol) continue
      for (let row = range.startRow; row <= range.endRow; row++) {
        result.push({ ...range, startRow: row, endRow: row })
        if (++work % 512 === 0) yield work
      }
    } else if (mode === 'vertical') {
      if (range.startRow === range.endRow) continue
      for (let col = range.startCol; col <= range.endCol; col++) {
        result.push({ ...range, startCol: col, endCol: col })
        if (++work % 512 === 0) yield work
      }
    } else if (range.startRow !== range.endRow || range.startCol !== range.endCol) {
      result.push({ ...range }); if (++work % 512 === 0) yield work
    }
  }
  const unique: CellRange[] = []
  for (const range of result) {
    const key = mergeRangeKey(range)
    if (!seen.has(key)) { seen.add(key); unique.push(range) }
    if (++work % 512 === 0) yield work
  }
  return unique
}
function mergeRangeKey(range: CellRange): string {
  return [range.startRow, range.startCol, range.endRow, range.endCol].join(':')
}
export function createSheetMergePlan(merges: readonly CellRange[], ranges: readonly CellRange[], action: SheetMergeAction): SheetMergePlan {
  return drainSheetRangePlan(iterateSheetMergePlan(merges, ranges, action))
}
export function* iterateSheetMergePlan(merges: readonly CellRange[], ranges: readonly CellRange[], action: SheetMergeAction): Generator<number, SheetMergePlan> {
  assertSheetCommandRanges(ranges)
  assertSheetCommandRanges(merges)
  if (action.kind === 'unmerge') {
    const removed = merges.filter(merge => ranges.some(range => sheetRangesIntersect(range, merge)))
    const removedSet = new Set(removed)
    return { added: [], removed, next: merges.filter(merge => !removedSet.has(merge)).map(merge => ({ ...merge })), permissionRanges: [...ranges, ...removed] }
  }
  // Exact repeats remain a no-op. The disjoint index detects intersecting rectangles
  // before row/column expansion, without a quadratic scan of merge tiles.
  const unique: CellRange[] = [], keys = new Set<string>()
  let work = 0
  for (const range of ranges) {
    const key = mergeRangeKey(range)
    if (!keys.has(key)) { keys.add(key); unique.push(range) }
    if (++work % 512 === 0) yield work
  }
  let root
  try { root = yield* iterateSheetCommandRangeIndex(unique) }
  catch (error) {
    if (error instanceof RangeError && error.message === '合并区域不能交叉。') throw new RangeError('多个合并区域不能交叉。')
    throw error
  }
  // A crossing rectangle can intersect a rectangle below/above its center.
  // Query every unique scope so those cross-level overlaps are rejected too.
  for (let index = 0; index < unique.length; index++) {
    for (const other of sheetCommandRangeIndexIntersections(root, unique[index]!)) if (other !== index) throw new RangeError('多个合并区域不能交叉。')
    if (++work % 512 === 0) yield work
  }
  const scopes = unique.filter(range => action.mode === 'horizontal' ? range.startCol !== range.endCol
    : action.mode === 'vertical' ? range.startRow !== range.endRow : range.startRow !== range.endRow || range.startCol !== range.endCol)
  const candidates = yield* iterateMergeRangesForMode(scopes, action.mode)
  const scopeKeys = new Set(scopes.map(mergeRangeKey)), removed: CellRange[] = []
  for (const merge of merges) {
    for (const index of sheetCommandRangeIndexIntersections(root, merge)) if (scopeKeys.has(mergeRangeKey(unique[index]!))) { removed.push(merge); break }
    if (++work % 512 === 0) yield work
  }
  if (removed.length && !action.isForceMerge) throw new RangeError('所选区域与现有合并单元格重叠。')
  // A repeated toolbar merge is a no-op, while the Facade's strict overlap check remains above.
  const existingKeys = new Set(merges.map(mergeRangeKey)), candidateKeys = new Set(candidates.map(mergeRangeKey))
  const added: CellRange[] = [], replacements: CellRange[] = [], next: CellRange[] = []
  for (const range of candidates) { if (!existingKeys.has(mergeRangeKey(range))) added.push(range); if (++work % 512 === 0) yield work }
  for (const merge of removed) { if (!candidateKeys.has(mergeRangeKey(merge))) replacements.push(merge); if (++work % 512 === 0) yield work }
  const replacementSet = new Set(replacements)
  for (const merge of merges) { if (!replacementSet.has(merge)) next.push({ ...merge }); if (++work % 512 === 0) yield work }
  for (const range of added) { next.push(range); if (++work % 512 === 0) yield work }
  return { added, removed: replacements, next, permissionRanges: [...ranges, ...removed] }
}

function modelHasContent(cell: SpreadsheetCell): boolean {
  return Boolean(cell.formula || cell.richText?.length || cell.image) || cell.value !== null && cell.value !== ''
}
function viewHasContent(cell: ExcelCellView): boolean {
  return Boolean(cell.formula || cell.richText?.length || cell.image) || cell.rawValue !== undefined && cell.rawValue !== null && cell.rawValue !== '' || cell.value !== ''
}
function resultForPlan<C>(
  plan: SheetMergePlan, action: SheetMergeAction, groups: readonly (readonly { cell: C }[])[], hasContent: (cell: C) => boolean,
): SheetMergeResult {
  const discardedContentCount = groups.reduce((count, cells) => count + Math.max(0, cells.reduce((size, position) => size + Number(hasContent(position.cell)), 0) - 1), 0)
  return { changed: false, discardedContentCount, requiresConfirmation: action.kind === 'merge' && !action.defaultMerge && discardedContentCount > 0,
    added: plan.added, removed: plan.removed }
}
function firstNonEmpty<C>(members: readonly { row: number; col: number; cell: C }[], hasContent: (cell: C) => boolean) {
  let first: typeof members[number] | undefined
  for (const member of members) if (hasContent(member.cell) && (!first || member.row < first.row || member.row === first.row && member.col < first.col)) first = member
  return first
}
function restoredBorder(master: CellStyle['border'], actual: CellStyle['border'], range: CellRange, row: number, col: number): CellStyle['border'] {
  const isAnchor = row === range.startRow && col === range.startCol
  const border = { ...(actual ?? {}) }
  const sides = ['top', 'bottom', 'left', 'right'] as const
  for (const side of sides) {
    if (!isAnchor && actual && Object.prototype.hasOwnProperty.call(actual, side)) continue
    const outer = side === 'top' ? row === range.startRow : side === 'bottom' ? row === range.endRow : side === 'left' ? col === range.startCol : col === range.endCol
    if (outer && master && Object.prototype.hasOwnProperty.call(master, side)) border[side] = structuredClone(master[side])
    else if (isAnchor) delete border[side]
  }
  return Object.keys(border).length ? border : undefined
}
function hasNonDefaultStyle(style: CellStyle): boolean {
  const normalized = { ...style }
  if (!normalized.border || !Object.keys(normalized.border).length) delete normalized.border
  if (normalized.wrapStrategy === 'overflow' && !normalized.wrap) delete normalized.wrapStrategy
  const stable = (_key: string, value: unknown): unknown => value && typeof value === 'object' && !Array.isArray(value)
    ? Object.fromEntries(Object.entries(value).sort(([left], [right]) => left.localeCompare(right))) : value
  return JSON.stringify(normalized, stable) !== JSON.stringify(defaultCellStyle(), stable)
}
function restoreUnmergedModelStyles(sheet: SpreadsheetSheet, ranges: readonly CellRange[]): void {
  const groups = partitionSheetCommandCells(ranges, Object.values(sheet.cells))
  for (const [index, range] of ranges.entries()) {
    const master = sheet.cells[range.startRow + ':' + range.startCol]
    if (!master) continue
    const style = structuredClone(master.style), expand = hasNonDefaultStyle(style)
    const positions = expand ? undefined : groups[index]
    const restore = (row: number, col: number) => {
      const key = row + ':' + col, previous = sheet.cells[key]
      if (!previous && !expand) return
      const border = restoredBorder(style.border, previous?.style.border, range, row, col)
      const nextStyle = { ...structuredClone(style), border }
      sheet.cells[key] = { ...(previous ?? createCell(row, col, null)), style: nextStyle }
    }
    if (positions) positions.forEach(cell => restore(cell.row, cell.col))
    else for (let row = range.startRow; row <= range.endRow; row++) for (let col = range.startCol; col <= range.endCol; col++) restore(row, col)
  }
}
function viewStyle(cell: ExcelCellView): CellStyle {
  const defaults = defaultCellStyle()
  return { font: { ...defaults.font, family: cell.fontFamily ?? defaults.font.family, size: cell.fontSize ?? defaults.font.size,
    bold: cell.bold ?? false, italic: cell.italic ?? false, underline: cell.underline ?? false, strike: cell.strike ?? false, color: cell.color ?? null },
    fill: cell.background ?? null, patternFill: cell.patternFill, horizontal: cell.align ?? defaults.horizontal, vertical: cell.vertical ?? defaults.vertical,
    wrap: cell.wrap ?? false, wrapStrategy: cell.wrapStrategy, border: cell.border, rotation: cell.rotation === 255 ? 0 : cell.rotation ?? 0,
    rotationVertical: cell.rotationVertical === true || cell.rotation === 255, indent: cell.indent ?? 0, shrinkToFit: cell.shrinkToFit ?? false,
    numberFormat: cell.rawNumberFormat ?? (cell.numberFormat ? SHEET_NUMBER_FORMATS[cell.numberFormat] : 'General'), metadata: cell.styleMetadata ?? undefined }
}
function withViewStyle(cell: ExcelCellView | undefined, style: CellStyle): ExcelCellView {
  return { ...(cell ?? { value: '', rawValue: null }), fontFamily: style.font.family, fontSize: style.font.size,
    bold: style.font.bold, italic: style.font.italic, underline: style.font.underline, strike: style.font.strike, color: style.font.color,
    background: style.fill, patternFill: style.patternFill ?? null, align: style.horizontal, vertical: style.vertical, wrap: style.wrap,
    wrapStrategy: style.wrapStrategy ?? (style.wrap ? 'wrap' : 'overflow'), border: style.border ?? {}, rotation: style.rotation ?? 0,
    rotationVertical: style.rotationVertical ?? false, indent: style.indent ?? 0, shrinkToFit: style.shrinkToFit ?? false,
    rawNumberFormat: style.numberFormat, numberFormat: undefined, styleMetadata: style.metadata ?? null }
}
/** A relocated donor replaces the whole cell; undefined view fields otherwise inherit the old master during model adaptation. */
function relocatedViewCell(source: ExcelCellView): ExcelCellView {
  const cell = withViewStyle(structuredClone(source), viewStyle(source))
  return { ...cell, hyperlink: cell.hyperlink ?? null, metadata: cell.metadata ?? null, richText: cell.richText ?? null, image: cell.image ?? null,
    dataType: cell.dataType ?? (cell.formula ? 'formula' : cell.rawValue !== undefined ? inferSheetCellValueType(cell.rawValue) : undefined),
    cachedDataType: cell.formula ? cell.cachedDataType === undefined
      ? cell.rawValue === undefined || cell.rawValue === null ? null : inferSheetCellValueType(cell.rawValue)
      : cell.cachedDataType : null }
}
function viewMergeRanges(sheet: ExcelSheetView): CellRange[] {
  return (sheet.merges ?? []).map(value => {
    const [start, end] = value.split(':'), first = parseCellKey(start ?? ''), last = parseCellKey(end ?? start ?? '')
    if (!first || !last) throw new RangeError('合并区域坐标无效。')
    return { startRow: first.row, startCol: first.col, endRow: last.row, endCol: last.col }
  })
}

export function applySheetMergeCommand(
  sheet: SpreadsheetSheet, ranges: readonly CellRange[], action: SheetMergeAction, userId = 'local-user',
): SheetMergeResult {
  return drainSheetRangePlan(iterateApplySheetMergePlan(sheet, createSheetMergePlan(sheet.mergedRanges, ranges, action), action, userId))
}
/** A prepared painter plan is reused for preview and apply; sparse member scans yield. */
export function* iterateApplySheetMergePlan(sheet: SpreadsheetSheet, plan: SheetMergePlan, action: SheetMergeAction,
  userId = 'local-user', preview = false): Generator<number, SheetMergeResult> {
  assertSheetRangesEditable(sheet, plan.permissionRanges, userId)
  if (action.kind === 'merge') assertFormulaSpillMerge(sheet, plan.added)
  const source: Array<{ row: number; col: number; cell: SpreadsheetCell }> = []
  let work = 0
  for (const key in sheet.cells) if (Object.hasOwn(sheet.cells, key)) {
    const cell = sheet.cells[key]!
    source.push({ row: cell.row, col: cell.col, cell })
    if (++work % 512 === 0) yield work
  }
  const groups = yield* iteratePartitionSheetCommandCells(plan.added, source)
  let discardedContentCount = 0
  for (const group of groups) {
    let content = 0
    for (const member of group) { content += Number(modelHasContent(member.cell)); if (++work % 512 === 0) yield work }
    discardedContentCount += Math.max(0, content - 1)
  }
  const result: SheetMergeResult = { changed: false, discardedContentCount, requiresConfirmation: action.kind === 'merge' && !action.defaultMerge && discardedContentCount > 0,
    added: plan.added, removed: plan.removed }
  if (preview || result.requiresConfirmation || !plan.added.length && !plan.removed.length) return result
  if (action.kind === 'unmerge') restoreUnmergedModelStyles(sheet, plan.removed)
  else for (const [index, range] of plan.added.entries()) {
    const members = groups[index]!
    const first = firstNonEmpty(members, modelHasContent)
    if (first && (first.row !== range.startRow || first.col !== range.startCol)) {
      const key = range.startRow + ':' + range.startCol
      sheet.cells[key] = { ...structuredClone(first.cell), id: key, row: range.startRow, col: range.startCol }
    }
    for (const position of members) {
      if (position.row === range.startRow && position.col === range.startCol) continue
      sheet.cells[position.row + ':' + position.col] = clearSpreadsheetCellContent(position.cell)
      if (++work % 512 === 0) yield work
    }
    if (++work % 512 === 0) yield work
  }
  sheet.mergedRanges = plan.next
  for (const range of plan.added) { sheet.rowCount = Math.max(sheet.rowCount ?? 0, range.endRow + 1); sheet.columnCount = Math.max(sheet.columnCount ?? 0, range.endCol + 1) }
  result.changed = true
  return result
}
export function applySheetViewMergeCommand(
  sheet: ExcelSheetView, ranges: readonly CellRange[], action: SheetMergeAction, userId = 'local-user',
): SheetMergeResult {
  const plan = createSheetMergePlan(viewMergeRanges(sheet), ranges, action)
  assertSheetRangesEditable(sheet, plan.permissionRanges, userId)
  if (action.kind === 'merge') assertFormulaSpillMerge(sheet, plan.added)
  const cells = Object.entries(sheet.cells).flatMap(([key, cell]) => {
    const position = parseCellKey(key)
    return position ? [{ ...position, cell }] : []
  })
  const groups = partitionSheetCommandCells(plan.added, cells)
  const result = resultForPlan(plan, action, groups, viewHasContent)
  if (result.requiresConfirmation || !plan.added.length && !plan.removed.length) return result
  if (action.kind === 'unmerge') {
    const removedGroups = partitionSheetCommandCells(plan.removed, cells)
    for (const [index, range] of plan.removed.entries()) {
      const master = sheet.cells[cellKey(range.startRow, range.startCol)]
      if (!master) continue
      const style = viewStyle(master), expand = hasNonDefaultStyle(style)
      const restore = (row: number, col: number) => {
        const key = cellKey(row, col), previous = sheet.cells[key]
        if (!previous && !expand) return
        sheet.cells[key] = withViewStyle(previous, { ...structuredClone(style), border: restoredBorder(style.border, previous?.border, range, row, col) })
      }
      if (!expand) removedGroups[index]!.forEach(position => restore(position.row, position.col))
      else for (let row = range.startRow; row <= range.endRow; row++) for (let col = range.startCol; col <= range.endCol; col++) restore(row, col)
    }
  } else for (const [index, range] of plan.added.entries()) {
    const members = groups[index]!
    const first = firstNonEmpty(members, viewHasContent)
    if (first && (first.row !== range.startRow || first.col !== range.startCol)) sheet.cells[cellKey(range.startRow, range.startCol)] = relocatedViewCell(first.cell)
    for (const position of members) {
      if (position.row !== range.startRow || position.col !== range.startCol) sheet.cells[cellKey(position.row, position.col)] = clearSheetViewCellContent(position.cell)
    }
  }
  sheet.merges = plan.next.map(range => cellKey(range.startRow, range.startCol) + ':' + cellKey(range.endRow, range.endCol))
  for (const range of plan.added) { sheet.rowCount = Math.max(sheet.rowCount, range.endRow + 1); sheet.columnCount = Math.max(sheet.columnCount, range.endCol + 1) }
  result.changed = true
  return result
}

export function previewSheetMergeCommand(
  sheet: SpreadsheetSheet, ranges: readonly CellRange[], action: SheetMergeAction, userId = 'local-user',
): SheetMergeResult {
  return drainSheetRangePlan(iterateApplySheetMergePlan(sheet, createSheetMergePlan(sheet.mergedRanges, ranges, action), action, userId, true))
}
