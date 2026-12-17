import { SheetAxes } from '../../domain/sheet-axis-structure.ts'
import { normalizeNativeEditableRanges, type NativeSheetEditableRange } from '../../domain/sheet-native-editable-ranges.ts'
import { nativeEditableRangeCandidates, nativeEditableRangePermits, type NativeEditableRangeAccess } from './sheet-native-editable-range-access.ts'
import type { CellRange, SpreadsheetCell, SpreadsheetSheet, WorkbookModel } from '../../domain/model.ts'
import { nativeSheetRestriction, normalizeNativeSheetProtection, type NativeSheetProtection, type NativeSheetProtectionFlag } from '../../domain/sheet-native-protection.ts'
import { equivalentModelData } from '../../platform/commands/model-equivalence.ts'
import { resolveSheetCellStyle, resolveSheetStyleSource } from '../sheet-workbench/sheet-style-inheritance.ts'
import { assertNativeWorkbookStructure } from './workbook-native-capabilities.ts'
import { sheetRangeThemeHiddenRowSpans } from '../sheet-workbench/sheet-range-theme-resolver.ts'

const transitions = new WeakMap<WorkbookModel, Map<string, { before: string; after: string }>>()
const editableRangeTransitions = new WeakMap<WorkbookModel, { id: string; before?: NativeSheetEditableRange[]; after?: NativeSheetEditableRange[] }>()

export function authorizeNativeEditableRangeChange(candidate: WorkbookModel, before: SpreadsheetSheet): void {
  const after = candidate.sheets.find(item => item.id === before.id)
  if (!after) throw new Error('可编辑区域所属工作表不存在。')
  editableRangeTransitions.set(candidate, { id: before.id,
    before: before.nativeEditableRanges && normalizeNativeEditableRanges(before.nativeEditableRanges),
    after: after.nativeEditableRanges && normalizeNativeEditableRanges(after.nativeEditableRanges) })
}

export function copyNativeEditableRangeTransition(source: WorkbookModel, target: WorkbookModel): void {
  const grant = editableRangeTransitions.get(source)
  if (grant && same(source.sheets.find(sheet => sheet.id === grant.id)?.nativeEditableRanges ?? [], grant.after ?? [])
    && same(target.sheets.find(sheet => sheet.id === grant.id)?.nativeEditableRanges ?? [], grant.after ?? [])) editableRangeTransitions.set(target, grant)
}

const axisPlans = new WeakMap<WorkbookModel, { before: string; after: string }>()
const signature = (value: NativeSheetProtection | undefined) => JSON.stringify(value ?? null)

/** Structural transforms check the original cells before moving coordinates.
 * Bind their complete result so subsequent arbitrary mutations cannot use it. */
export function authorizeNativeAxisPlan(before: WorkbookModel, after: WorkbookModel): void {
  if (before.sheets.some(sheet => sheet.nativeProtection?.flags.sheet === true || sheet.nativeEditableRanges?.length)) axisPlans.set(after, { before: JSON.stringify(before), after: JSON.stringify(after) })
}
export function copyNativeAxisPlan(source: WorkbookModel, target: WorkbookModel): void {
  const grant = axisPlans.get(source)
  if (grant && grant.after === JSON.stringify(source) && grant.after === JSON.stringify(target)) axisPlans.set(target, grant)
}
export function isAuthorizedNativeAxisPlan(before: WorkbookModel, after: WorkbookModel): boolean {
  const grant = axisPlans.get(after)
  return !!grant && grant.before === JSON.stringify(before) && grant.after === JSON.stringify(after)
}

/** Resolve sparse inherited protection without expanding whole rows/columns.
 * Direct cells are counted once within homogeneous inherited-style rectangles. */
export function nativeRangeHasLockState(workbook: WorkbookModel, sheet: SpreadsheetSheet, range: CellRange, locked: boolean): boolean {
  if (range.startRow === range.endRow && range.startCol === range.endCol) return nativeCellLocked(workbook, sheet, range.startRow, range.startCol) === locked
  const rows = new Set([range.startRow, range.endRow + 1]), cols = new Set([range.startCol, range.endCol + 1])
  const add = (set: Set<number>, start: number, end: number, low: number, high: number) => {
    if (end < low || start > high) return
    set.add(Math.max(start, low)); set.add(Math.min(end + 1, high + 1))
  }
  for (const [axis, set, low, high] of [['row', rows, range.startRow, range.endRow], ['column', cols, range.startCol, range.endCol]] as const) {
    for (const key of Object.keys(axis === SheetAxes.Row ? sheet.rowStyles ?? {} : sheet.columnStyles ?? {})) add(set, Number(key), Number(key), low, high)
    for (const span of (axis === SheetAxes.Row ? sheet.rowStyleSpans : sheet.columnStyleSpans) ?? []) add(set, span.start, span.end, low, high)
  }
  // Header/footer edges and visibility transitions split the regions. Inside a
  // region each of the four row/column parities has one inherited style, even
  // when hidden rows toggle the displayed zebra stripes.
  const hidden = sheetRangeThemeHiddenRowSpans(sheet, workbook)
  for (const span of hidden) add(rows, span.start, span.end, range.startRow, range.endRow)
  const edge = (set: Set<number>, start: number, end: number, low: number, high: number) => {
    add(set, start, end, low, high); add(set, start, start, low, high); add(set, end, end, low, high)
  }
  for (const item of [...(sheet.rangeThemeRules ?? []).flatMap(rule => [rule.range, rule.styleRange ?? rule.range]), ...(workbook.tables ?? []).filter(table => table.sheetId === sheet.id).map(table => table.range)]) {
    edge(rows, item.startRow, item.endRow, range.startRow, range.endRow); edge(cols, item.startCol, item.endCol, range.startCol, range.endCol)
    let last = item.endRow
    for (let index = hidden.length - 1; index >= 0; index--) if (last >= hidden[index]!.start && last <= hidden[index]!.end) last = hidden[index]!.start - 1
    if (last >= item.startRow) add(rows, last, last, range.startRow, range.endRow)
  }
  const rowPoints = [...rows].sort((a, b) => a - b), colPoints = [...cols].sort((a, b) => a - b)
  const bucket = (points: number[], value: number) => {
    let low = 0, high = points.length - 1
    while (low + 1 < high) { const middle = (low + high) >>> 1; if (points[middle]! <= value) low = middle; else high = middle }
    return low
  }
  const direct = new Map<string, number>()
  for (const cell of Object.values(sheet.cells)) {
    if (cell.row < range.startRow || cell.row > range.endRow || cell.col < range.startCol || cell.col > range.endCol) continue
    if (nativeCellLocked(workbook, sheet, cell.row, cell.col) === locked) return true
    const key = `${bucket(rowPoints, cell.row)}:${bucket(colPoints, cell.col)}:${cell.row % 2}:${cell.col % 2}`
    direct.set(key, (direct.get(key) ?? 0) + 1)
  }
  for (let row = 0; row + 1 < rowPoints.length; row++) for (let col = 0; col + 1 < colPoints.length; col++) {
    for (let dr = 0; dr < 2; dr++) for (let dc = 0; dc < 2; dc++) {
      const r = rowPoints[row]! + dr, c = colPoints[col]! + dc
      if (r >= rowPoints[row + 1]! || c >= colPoints[col + 1]!) continue
      const area = Math.ceil((rowPoints[row + 1]! - r) / 2) * Math.ceil((colPoints[col + 1]! - c) / 2)
      if ((direct.get(`${row}:${col}:${r % 2}:${c % 2}`) ?? 0) === area) continue
      if ((resolveSheetCellStyle(sheet, r, c, undefined, workbook).protection?.locked !== false) === locked) return true
    }
  }
  return false
}
export function nativeRangeHasLocked(workbook: WorkbookModel, sheet: SpreadsheetSheet, range: CellRange): boolean {
  return nativeRangeHasLockState(workbook, sheet, range, true)
}
export function canNativeRangeSelect(workbook: WorkbookModel, sheet: SpreadsheetSheet, range: CellRange): boolean {
  return !([true, false] as const).some(locked => nativeSheetRestriction(sheet.nativeProtection, locked ? 'selectLockedCells' : 'selectUnlockedCells')
    && nativeRangeHasLockState(workbook, sheet, range, locked))
}

/** Called only by the password command after checking its live owner and hash.
 * The grant is attached to the detached candidate, never serialized. */
export function authorizeNativeProtectionChange(candidate: WorkbookModel, sheetId: string, before: NativeSheetProtection | undefined): void {
  const sheet = candidate.sheets.find(item => item.id === sheetId)
  if (!sheet) throw new Error('保护工作表不存在。')
  const grants = transitions.get(candidate) ?? new Map()
  grants.set(sheetId, { before: signature(before), after: signature(sheet.nativeProtection) }); transitions.set(candidate, grants)
}
export function nativeCellLocked(workbook: WorkbookModel, sheet: SpreadsheetSheet, row: number, col: number): boolean {
  return resolveSheetCellStyle(sheet, row, col, sheet.cells[`${row}:${col}`], workbook).protection?.locked !== false
}
export function nativeFormulaHidden(workbook: WorkbookModel, sheet: SpreadsheetSheet, row: number, col: number): boolean {
  return sheet.nativeProtection?.flags.sheet === true && resolveSheetCellStyle(sheet, row, col, sheet.cells[`${row}:${col}`], workbook).protection?.hidden === true
}
/** A cell interaction may disclose the evaluated value, not a hidden formula or its edit metadata. */
export function nativeFormulaValueOnly(cell: SpreadsheetCell): SpreadsheetCell {
  const metadata = cell.metadata && { ...cell.metadata }
  // The importer retains a complete raw cell in `source`, including the authored
  // formula. Drop it only from this interaction copy, not from save snapshots.
  if (metadata) for (const key of ['source', 'nativeFormula', 'unresolvedNativeFormula', 'tableCalculatedColumn', 'publicSharedFormulaId',
    'formulaSpill', 'formulaSpillBlocked', 'formulaSpillOwner', 'formulaHyperlink', 'formulaImage', 'formulaPresentation',
    'chartDependencyDateSource', 'chartDependencyFormulaSource', 'nativeCellMetadata', 'officeCellMetadataOutput']) delete metadata[key]
  const dataType = cell.cachedDataType ?? (cell.dataType !== 'formula' ? cell.dataType
    : cell.value === null ? 'empty' : typeof cell.value === 'string' ? 'text' : typeof cell.value)
  // A pending edit can use the authored expression as its display until a cache exists.
  let display = cell.display
  if (cell.value === null) display = ''
  else if (display === cell.formula || (cell.formula?.startsWith('=') && display === cell.formula.slice(1))) display = String(cell.value)
  return { ...cell, formula: null, display, dataType, cachedDataType: undefined,
    metadata: metadata && Object.keys(metadata).length ? metadata : undefined }
}

export function canNativeCellEdit(workbook: WorkbookModel, sheet: SpreadsheetSheet, row: number, col: number, access?: NativeEditableRangeAccess): boolean {
  return sheet.nativeProtection?.flags.sheet !== true || !nativeCellLocked(workbook, sheet, row, col)
    || nativeEditableRangeCandidates(sheet, row, col).some(rule => nativeEditableRangePermits(rule) || access?.(sheet, rule) === true)
}
export function canNativeCellSelect(workbook: WorkbookModel, sheet: SpreadsheetSheet, row: number, col: number): boolean {
  return !nativeSheetRestriction(sheet.nativeProtection, nativeCellLocked(workbook, sheet, row, col) ? 'selectLockedCells' : 'selectUnlockedCells')
}
export function assertNativeSheetOperation(sheet: { nativeProtection?: SpreadsheetSheet['nativeProtection'] | null }, flag: NativeSheetProtectionFlag): void {
  if (nativeSheetRestriction(sheet.nativeProtection ?? undefined, flag)) throw new Error(`工作表保护不允许此操作（${flag}）。`)
}
export function assertNativeCellEdit(workbook: WorkbookModel, sheet: SpreadsheetSheet, row: number, col: number, access?: NativeEditableRangeAccess): void {
  if (!canNativeCellEdit(workbook, sheet, row, col, access)) throw new Error('该单元格已锁定，请先撤销工作表保护。')
}

const content = (cell: SpreadsheetCell | undefined) => ({ formula: cell?.formula ?? null,
  value: cell?.formula ? undefined : cell?.value ?? null, dataType: cell?.formula ? undefined : cell?.dataType,
  richText: cell?.richText, body: cell?.metadata?.publicBody, image: cell?.image, sparkline: cell?.sparkline })
const same = equivalentModelData

function inheritedProtection(workbook: WorkbookModel, sheet: SpreadsheetSheet): unknown {
  const project = (value: Parameters<typeof resolveSheetStyleSource>[0]) => {
    const protection = resolveSheetStyleSource(value, workbook)?.protection
    return protection ? { locked: protection.locked !== false, hidden: protection.hidden === true } : null
  }
  const points = (values: SpreadsheetSheet['rowStyles']) => Object.entries(values ?? {}).map(([key, value]) => [key, project(value)])
    .filter(([, value]) => value !== null).sort(([a], [b]) => String(a).localeCompare(String(b)))
  const spans = (values: SpreadsheetSheet['rowStyleSpans']) => (values ?? []).map(span => ({ start: span.start, end: span.end, value: project(span.value) })).filter(span => span.value !== null)
  return { workbook: project(workbook.defaultStyle), sheet: project(sheet.defaultStyle), rows: points(sheet.rowStyles), columns: points(sheet.columnStyles),
    rowSpans: spans(sheet.rowStyleSpans), columnSpans: spans(sheet.columnStyleSpans),
    themes: (sheet.rangeThemeRules ?? []).map(rule => ({ range: rule.range, styleRange: rule.styleRange,
      sections: Object.fromEntries(Object.entries(workbook.rangeThemes?.[rule.themeName] ?? {}).filter(([key]) => key !== 'name' && key !== 'metadata')
        .map(([key, value]) => [key, project(value as Parameters<typeof project>[0])]).filter(([, value]) => value !== null)) })).filter(item => Object.keys(item.sections).length) }
}

/** Final candidate guard covers commands, generic mutations and Facade writes.
 * Derived formula values, display strings and measured row heights are excluded. */
export function assertNativeWorkbookChanges(before: WorkbookModel, after: WorkbookModel, historyProtection = false, rangeAccess?: NativeEditableRangeAccess): void {
  assertNativeWorkbookStructure(before, after, historyProtection)
  for (const next of after.sheets) {
    if (next.nativeProtection !== undefined) normalizeNativeSheetProtection(next.nativeProtection)
    if (next.nativeEditableRanges !== undefined) normalizeNativeEditableRanges(next.nativeEditableRanges)
  }
  if (isAuthorizedNativeAxisPlan(before, after)) return
  for (const previous of before.sheets) {
    const next = after.sheets.find(sheet => sheet.id === previous.id)
    // Deleting a worksheet is governed by workbook structure protection.
    if (!next) continue
    if (!same(previous.nativeProtection, next.nativeProtection)) {
      const grant = transitions.get(after)?.get(previous.id)
      if (!historyProtection && (!grant || grant.before !== signature(previous.nativeProtection) || grant.after !== signature(next.nativeProtection))) {
        throw new Error('请使用原生保护命令修改工作表保护，并验证现有密码。')
      }
    }
    if (!same(previous.nativeEditableRanges ?? [], next.nativeEditableRanges ?? [])) {
      const grant = editableRangeTransitions.get(after)
      if (previous.nativeProtection?.flags.sheet === true || !historyProtection
        && (grant?.id !== previous.id || !same(grant.before ?? [], previous.nativeEditableRanges ?? []) || !same(grant.after ?? [], next.nativeEditableRanges ?? []))) {
        throw new Error('请在未保护的工作表中使用可编辑区域命令修改规则。')
      }
    }
    if (previous.nativeProtection?.flags.sheet !== true) continue
    if (!same(inheritedProtection(before, previous), inheritedProtection(after, next))) throw new Error('保护期间不能通过默认样式、行列样式或主题修改锁定状态。')
    const inheritedStyleChanged = !same([before.defaultStyle, before.styles, before.rangeThemes, previous.defaultStyle, previous.rowStyles, previous.columnStyles,
      previous.rowStyleSpans, previous.columnStyleSpans, previous.rangeThemeRules], [after.defaultStyle, after.styles, after.rangeThemes, next.defaultStyle, next.rowStyles,
      next.columnStyles, next.rowStyleSpans, next.columnStyleSpans, next.rangeThemeRules])
    for (const axis of ['row', 'column'] as const) {
      const first = (axis === SheetAxes.Row ? previous.rowCount : previous.columnCount) ?? (axis === SheetAxes.Row ? 1048576 : 16384)
      const last = (axis === SheetAxes.Row ? next.rowCount : next.columnCount) ?? (axis === SheetAxes.Row ? 1048576 : 16384)
      if (first !== last) {
        assertNativeSheetOperation(previous, axis === SheetAxes.Row ? last > first ? 'insertRows' : 'deleteRows' : last > first ? 'insertColumns' : 'deleteColumns')
        throw new Error('保护期间的行列结构变更必须使用行列命令。')
      }
    }
    const fields = (flag: NativeSheetProtectionFlag, keys: readonly (keyof SpreadsheetSheet)[]) => {
      if (keys.some(key => !same(previous[key], next[key]))) assertNativeSheetOperation(previous, flag)
    }
    fields('formatCells', ['defaultStyle', 'rowStyles', 'columnStyles', 'rowStyleSpans', 'columnStyleSpans', 'rowStylePriority', 'rangeThemeRules', 'conditionalFormats', 'mergedRanges'])
    fields('formatRows', ['rowHeights', 'rowHeightSpans', 'defaultRowHeight', 'defaultRowAutoHeight', 'rowAutoHeightSpans', 'hiddenRows', 'rowHiddenSpans'])
    fields('formatColumns', ['columnWidths', 'columnWidthSpans', 'defaultColumnWidth', 'hiddenColumns', 'columnHiddenSpans'])
    fields('objects', ['images', 'shapes', 'drawingState', 'backgroundImage', 'cellNotes', 'cellThreads'])
    fields('autoFilter', ['autoFilter'])
    if (!same(previous.dataValidations, next.dataValidations)) throw new Error('保护期间不能修改数据验证规则。')
    if (!same(previous.outline, next.outline)) throw new Error('保护期间不能修改分组结构。')
    for (const key of new Set([...Object.keys(previous.cells), ...Object.keys(next.cells)])) {
      const oldCell = previous.cells[key], newCell = next.cells[key], cell = oldCell ?? newCell
      if (!cell || !inheritedStyleChanged && same(oldCell, newCell)) continue
      if (!same(content(oldCell), content(newCell))) assertNativeCellEdit(before, previous, cell.row, cell.col, rangeAccess)
      if (!same(oldCell?.hyperlink ?? null, newCell?.hyperlink ?? null)) {
        assertNativeSheetOperation(previous, 'insertHyperlinks'); assertNativeCellEdit(before, previous, cell.row, cell.col, rangeAccess)
      }
      const oldStyle = resolveSheetCellStyle(previous, cell.row, cell.col, oldCell, before)
      const newStyle = resolveSheetCellStyle(next, cell.row, cell.col, newCell, after)
      // Native locked/hidden flags cannot be changed while protection is active,
      // even when ordinary cell formatting is allowed.
      if (!same(oldStyle.protection ?? {}, newStyle.protection ?? {})) throw new Error('请先撤销工作表保护再修改锁定或隐藏公式状态。')
      if (!same(oldStyle, newStyle)) assertNativeSheetOperation(previous, 'formatCells')
    }
    if (!same(before.charts?.filter(item => item.sheetId === previous.id), after.charts?.filter(item => item.sheetId === previous.id))
      || !same(before.slicers?.filter(item => item.hostSheetId === previous.id), after.slicers?.filter(item => item.hostSheetId === previous.id))) assertNativeSheetOperation(previous, 'objects')
    if (!same(before.pivotTables?.filter(item => item.anchor.subUnitId === previous.id), after.pivotTables?.filter(item => item.anchor.subUnitId === previous.id))) assertNativeSheetOperation(previous, 'pivotTables')
  }
}
