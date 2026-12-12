import type { CellRange, CellScalar, CellStyle, SpreadsheetSheet, WorkbookModel } from '../../domain/model.ts'
import { nativeSheetRestriction } from '../../domain/sheet-native-protection.ts'
import { normalizeSheetCellValueType } from '../../domain/sheet-cell-value.ts'
import { parseCellKey } from '../../services/excelViewAdapter.ts'
import { canNativeRangeSelect, nativeFormulaHidden, nativeRangeHasLocked } from './sheet-native-capabilities.ts'
import { validateSheetName } from '../sheet-workbench/sheet-workbench.ts'
import { sheetAxisMaximum, type SheetAxisEdit } from '../../domain/sheet-axis-structure.ts'
import { sheetAxisStructureAffectedRange } from '../sheet-workbench/sheet-axis-structure-command.ts'
import { revisionStyleChanges, revisionStyleMatches, type RevisionStyleChange } from './workbook-revision-style.ts'
import { resolveSheetCellStyle } from '../sheet-workbench/sheet-style-inheritance.ts'
import { currentSheetAxisInterval } from '../sheet-workbench/sheet-axis-identities.ts'
import { sheetFormulaSpillRanges } from '../sheet-workbench/sheet-formula-spill-protection.ts'
import { indexFixedFormulaRanges, protectedFormulaArrayRange } from '../formula/formula-fixed-array.ts'
import { sheetCommandRangeIndexIntersections, sheetRangesIntersect, subtractSheetCommandRange, type SheetRangeIndexNode } from '../sheet-workbench/sheet-range-command.ts'
import { revisionCellHasContent, workbookReviewMoveRange, workbookRevisionMoveCanReturn, type WorkbookRevisionMove, type WorkbookRevisionMoveTargets } from './workbook-revision-move.ts'

export type WorkbookRevisionAction = 'accept' | 'reject'
export interface WorkbookRevisionCell {
  value: CellScalar
  formula?: string
  dataType: string
}
export interface WorkbookRevisionAxis {
  action: 'insertRow' | 'deleteRow' | 'insertCol' | 'deleteCol'
  start: number
  end: number
  currentInterval?: { start: number; end: number } | null
  removedCells?: Array<{ row: number; column: number; cell: WorkbookRevisionCell; styleId?: number }>
}
export interface WorkbookRevisionEntry {
  logId: string
  revisionId: number
  nativeSheetId?: number
  address?: string
  currentAddress?: string | null
  kind: string
  author: string
  dateTime: string
  before?: WorkbookRevisionCell
  after?: WorkbookRevisionCell
  cellStyles?: { before: number; after: number }
  sheetRename?: { previousName: string; currentName: string }
  rowColumn?: WorkbookRevisionAxis
  cellMove?: WorkbookRevisionMove
  reviewed?: WorkbookRevisionAction
  canReject: boolean
}
interface WorkbookRevisionDecision {
  logId: string
  revisionId: number
  action: WorkbookRevisionAction
  actor: string
  guid: string
  dateTime: string
}
interface WorkbookRevisionSource {
  version: 1
  sheets: Array<{ sheetKey: string; nativeId: number }>
  entries?: WorkbookRevisionEntry[]
  decisions?: WorkbookRevisionDecision[]
  restoredStyles?: Record<number, CellStyle>
}
export interface WorkbookRevisionRow extends WorkbookRevisionEntry {
  sheetId?: string
  sheetName?: string
  styleChanges?: RevisionStyleChange[]
  canAccept: boolean
  canLocate: boolean
  canLocateSource?: boolean
  liveRange?: CellRange
  sourceSheetName?: string
  sourceLocation?: { sheetId: string; range: CellRange }
  moveTargets?: WorkbookRevisionMoveTargets
}
/** A source that has disappeared or split must never fall back to the destination. */
export function workbookRevisionLocation(row: WorkbookRevisionRow, side: 'destination' | 'source' = 'destination') {
  if (side === 'source') {
    if (!row.canLocateSource) return undefined
    if (row.sourceLocation) return { sheetId: row.sourceLocation.sheetId, range: { ...row.sourceLocation.range } }
    return row.moveTargets ? { sheetId: row.moveTargets.sourceSheetId, range: { ...row.moveTargets.source } } : undefined
  }
  return row.canLocate && row.sheetId && row.liveRange ? { sheetId: row.sheetId, range: { ...row.liveRange } } : undefined
}

export interface WorkbookReviewAccess {
  canView(sheet: SpreadsheetSheet, range?: CellRange): boolean
  canEdit(sheet: SpreadsheetSheet, range?: CellRange): boolean
}

function sourceOf(workbook: Pick<WorkbookModel, 'metadata'>): WorkbookRevisionSource | undefined {
  const source = workbook.metadata?.nativeWorkbookRevisions as WorkbookRevisionSource | undefined
  return source?.version === 1 && Array.isArray(source.sheets) ? source : undefined
}
export function hasWorkbookReview(workbook: Pick<WorkbookModel, 'metadata'>): boolean {
  return !!sourceOf(workbook)?.entries?.length
}

export function restoredWorkbookRevisionStyle(workbook: WorkbookModel, id: number): CellStyle | undefined {
  if (!Number.isSafeInteger(id) || id < 0 || id > 65_535) return undefined
  return sourceOf(workbook)?.restoredStyles?.[id]
}

export function workbookRevisionTarget(entry: WorkbookRevisionEntry) {
  const address = entry.currentAddress === undefined ? entry.address : entry.currentAddress
  const position = entry.kind === 'rcc' && address && /^[A-Z]{1,3}[1-9]\d{0,6}$/i.test(address) ? parseCellKey(address) : undefined
  if (!position || position.row >= 1_048_576 || position.col >= 16_384) return undefined
  const { row, col } = position
  return { row, col, range: { startRow: row, endRow: row, startCol: col, endCol: col } }
}

export function workbookRevisionAxisEdit(entry: WorkbookRevisionEntry): Extract<SheetAxisEdit, { kind: 'insert' | 'delete' }> | undefined {
  const change = entry.rowColumn
  if (entry.kind !== 'rrc' || !change || !['insertRow', 'deleteRow', 'insertCol', 'deleteCol'].includes(change.action)) return undefined
  const axis = change.action.endsWith('Row') ? 'row' : 'column'
  if (!Number.isSafeInteger(change.start) || !Number.isSafeInteger(change.end) || change.start < 0 || change.end < change.start || change.end >= sheetAxisMaximum(axis)) return undefined
  return { axis, kind: change.action.startsWith('insert') ? 'delete' : 'insert', start: change.start, count: change.end - change.start + 1 }
}

function currentCellRange(sheet: SpreadsheetSheet, range: CellRange): CellRange | undefined {
  const rows = currentSheetAxisInterval(sheet, 'row', { start: range.startRow, end: range.endRow })
  const columns = currentSheetAxisInterval(sheet, 'column', { start: range.startCol, end: range.endCol })
  if (!rows || !columns) return undefined
  return { startRow: rows.start, endRow: rows.end, startCol: columns.start, endCol: columns.end }
}

function axisRange(sheet: SpreadsheetSheet, edit: NonNullable<ReturnType<typeof workbookRevisionAxisEdit>>,
  current: WorkbookRevisionAxis['currentInterval'], location: boolean): CellRange | undefined {
  const rows = sheet.rowCount ?? sheetAxisMaximum('row'), columns = sheet.columnCount ?? sheetAxisMaximum('column')
  const limit = edit.axis === 'row' ? rows : columns
  if (current === null || current && (!Number.isSafeInteger(current.start) || !Number.isSafeInteger(current.end)
    || current.start < 0 || current.start > current.end || current.end >= sheetAxisMaximum(edit.axis))) return undefined
  const range = currentSheetAxisInterval(sheet, edit.axis, current ?? { start: edit.start, end: edit.start + edit.count - 1 })
  if (!range || location && range.start >= limit) return undefined
  const end = location ? Math.min(edit.kind === 'insert' ? range.start : range.end, limit - 1) : Math.max(range.end, range.start + edit.count - 1)
  return edit.axis === 'row' ? { startRow: range.start, endRow: end, startCol: 0, endCol: columns - 1 }
    : { startRow: 0, endRow: rows - 1, startCol: range.start, endCol: end }
}

function canRestoreAxis(entry: WorkbookRevisionEntry, workbook: WorkbookModel, sheet: SpreadsheetSheet, edit: NonNullable<ReturnType<typeof workbookRevisionAxisEdit>>, access: WorkbookReviewAccess): boolean {
  if (!entry.canReject || sheet.metadata?.officeAxisIdentity || !access.canEdit(sheet, sheetAxisStructureAffectedRange(sheet, edit))) return false
  // A migrated interval can still be located. Restored cell addresses, however,
  // belong to the original coordinates. Only an unchanged interval is reversible.
  const current = entry.rowColumn?.currentInterval
  if (current === null || current && (current.start !== edit.start
    || current.end !== (edit.kind === 'delete' ? edit.start + edit.count - 1 : edit.start))) return false
  const operation = edit.axis === 'row' ? edit.kind === 'insert' ? 'insertRows' : 'deleteRows'
    : edit.kind === 'insert' ? 'insertColumns' : 'deleteColumns'
  if (nativeSheetRestriction(sheet.nativeProtection, operation)) return false
  const limit = (edit.axis === 'row' ? sheet.rowCount : sheet.columnCount) ?? sheetAxisMaximum(edit.axis)
  if (edit.kind === 'insert') {
    if (edit.start > limit || edit.start + edit.count > sheetAxisMaximum(edit.axis)) return false
    // Inserting inside a merge extends it over the restored coordinates.
    // Such cells would be covered and the historical values inaccessible.
    const crossing = sheet.mergedRanges.filter(merge => edit.axis === 'row'
      ? merge.startRow < edit.start && edit.start <= merge.endRow
      : merge.startCol < edit.start && edit.start <= merge.endCol)
    const seen = new Set<number>()
    const crossLimit = edit.axis === 'row' ? sheet.columnCount ?? sheetAxisMaximum('column') : sheet.rowCount ?? sheetAxisMaximum('row')
    for (const { row, column, cell, styleId } of entry.rowColumn?.removedCells ?? []) {
      const axis = edit.axis === 'row' ? row : column, cross = edit.axis === 'row' ? column : row
      if (!Number.isSafeInteger(row) || !Number.isSafeInteger(column) || axis < edit.start || axis >= edit.start + edit.count
        || cross < 0 || cross >= crossLimit || row >= sheetAxisMaximum('row') || column >= sheetAxisMaximum('column')) return false
      if (crossing.some(merge => edit.axis === 'row' ? column >= merge.startCol && column <= merge.endCol
        : row >= merge.startRow && row <= merge.endRow)) return false
      const key = row * sheetAxisMaximum('column') + column
      if (seen.has(key) || cell.formula && sheet.nativeProtection?.flags.sheet
        || styleId !== undefined && (nativeSheetRestriction(sheet.nativeProtection, 'formatCells') || !restoredWorkbookRevisionStyle(workbook, styleId))) return false
      seen.add(key)
    }
    return true
  }
  if (edit.count >= limit || edit.start + edit.count > limit) return false
  const last = edit.start + edit.count - 1
  const removed = edit.axis === 'row'
    ? { startRow: edit.start, endRow: last, startCol: 0, endCol: sheetAxisMaximum('column') - 1 }
    : { startRow: 0, endRow: sheetAxisMaximum('row') - 1, startCol: edit.start, endCol: last }
  if (sheet.nativeProtection?.flags.sheet && nativeRangeHasLocked(workbook, sheet, removed)) return false
  const overlaps = (start: number, end: number) => start <= last && end >= edit.start
  const styles = edit.axis === 'row' ? sheet.rowStyles : sheet.columnStyles
  const spans = edit.axis === 'row' ? sheet.rowStyleSpans : sheet.columnStyleSpans
  if (Object.keys(styles ?? {}).some(key => overlaps(Number(key), Number(key))) || spans?.some(span => overlaps(span.start, span.end))
    || sheet.mergedRanges.some(range => edit.axis === 'row' ? overlaps(range.startRow, range.endRow) : overlaps(range.startCol, range.endCol))) return false
  const inside = (row: number, col: number) => {
    const index = edit.axis === 'row' ? row : col
    return index >= edit.start && index < edit.start + edit.count
  }
  return !Object.values(sheet.cells).some(cell => inside(cell.row, cell.col)
    && revisionCellHasContent(cell))
    && !sheet.cellNotes?.some(note => inside(note.row, note.col)) && !sheet.cellThreads?.some(thread => inside(thread.row, thread.col))
}

function canRestoreCell(entry: WorkbookRevisionEntry, workbook: WorkbookModel, sheet: SpreadsheetSheet, target: ReturnType<typeof workbookRevisionTarget>): boolean {
  if (!entry.canReject || !entry.before || !entry.after || !target || sheet.metadata?.officeAxisIdentity) return false
  // A revision of a now-covered cell cannot be restored by writing through
  // the merge: the visible owner and the recorded address are different.
  if (sheet.mergedRanges.some(merge => sheetRangesIntersect(merge, target.range)
    && (merge.startRow !== target.row || merge.startCol !== target.col))) return false
  const cell = sheet.cells[`${target.row}:${target.col}`]
  if (cell?.richText?.length || cell?.image || cell?.sparkline || cell?.metadata?.nativeFormula || cell?.metadata?.formulaSpillOwner
    || protectedFormulaArrayRange(cell, target.row, target.col)) return false
  if (entry.cellStyles) {
    const beforeStyle = restoredWorkbookRevisionStyle(workbook, entry.cellStyles.before)
    const afterStyle = restoredWorkbookRevisionStyle(workbook, entry.cellStyles.after)
    if (!beforeStyle || !afterStyle || nativeSheetRestriction(sheet.nativeProtection, 'formatCells')) return false
    const actual = resolveSheetCellStyle(sheet, target.row, target.col, cell, workbook)
    if (!revisionStyleMatches(actual, afterStyle)) return false
  }
  if ((cell?.formula ?? undefined) !== entry.after.formula) return false
  if (entry.after.formula) return true
  return (cell?.value ?? null) === entry.after.value && (entry.after.value === null
    || (normalizeSheetCellValueType(cell?.dataType) === 'error') === (entry.after.dataType === 'error'))
}

export function workbookReviewRows(workbook: WorkbookModel, access: WorkbookReviewAccess): WorkbookRevisionRow[] {
  const source = sourceOf(workbook)
  if (!source?.entries?.length) return []
  const decisionKey = (entry: Pick<WorkbookRevisionEntry, 'logId' | 'revisionId'>) => `${entry.logId}:${entry.revisionId}`
  const decisions = new Map((source.decisions ?? []).map(decision => [decisionKey(decision), decision.action]))
  const bindings = new Map(source.sheets.map(binding => [binding.nativeId, binding.sheetKey]))
  const sheets = new Map(workbook.sheets.map(sheet => [sheet.id, sheet]))
  const locked = workbook.nativeProtection?.flags.revisions === true
  const rows: WorkbookRevisionRow[] = []
  // Query once per sheet in this review pass. A cell can be reserved by an
  // array even when its own XML element was omitted from the workbook.
  const footprints = new Map<SpreadsheetSheet, { ranges: CellRange[]; index?: SheetRangeIndexNode }>()
  function overlapsArray(sheet: SpreadsheetSheet, range: CellRange, allow?: 'anchor' | 'whole' | 'row' | 'column') {
    let data = footprints.get(sheet)
    if (!data) {
      const ranges = sheetFormulaSpillRanges(sheet)
      data = { ranges }
      try { data.index = indexFixedFormulaRanges(ranges) }
      catch (error) { if (!(error instanceof RangeError)) throw error }
      footprints.set(sheet, data)
    }
    // Invalid overlapping caches cannot safely identify a unique owner.
    if (!data.index) return data.ranges.some(item => item.startRow <= range.endRow && item.endRow >= range.startRow
      && item.startCol <= range.endCol && item.endCol >= range.startCol)
    for (const id of sheetCommandRangeIndexIntersections(data.index, range)) {
      const item = data.ranges[id]!
      if (allow === 'row' && item.startRow === range.startRow || allow === 'column' && item.startCol === range.startCol) continue
      if (allow === 'anchor' && item.startRow === range.startRow && item.startCol === range.startCol) continue
      if (allow === 'whole' && range.startRow <= item.startRow && range.endRow >= item.endRow
        && range.startCol <= item.startCol && range.endCol >= item.endCol) continue
      return true
    }
    return false
  }
  // Returning a deleted row or column inserts before its former location. The
  // array can shift intact, but the cut may not split it or push its tail off-grid.
  function canInsertAxis(sheet: SpreadsheetSheet, edit: SheetAxisEdit) {
    const limit = sheetAxisMaximum(edit.axis)
    const band = (start: number, end: number): CellRange => edit.axis === 'row'
      ? { startRow: start, endRow: end, startCol: 0, endCol: sheetAxisMaximum('column') - 1 }
      : { startRow: 0, endRow: sheetAxisMaximum('row') - 1, startCol: start, endCol: end }
    return !overlapsArray(sheet, band(edit.start, edit.start), edit.axis)
      && !overlapsArray(sheet, band(limit - edit.count, limit - 1))
  }
  // A visible cell can include protected coordinates outside a historical
  // selection. Retain the exact location for review, but check the owner too.
  const permitted = (action: 'canView' | 'canEdit', sheet: SpreadsheetSheet, range?: CellRange) =>
    access[action](sheet, range) && (!range || sheet.mergedRanges.every(merge => !sheetRangesIntersect(merge, range)
      || range.startRow <= merge.startRow && range.endRow >= merge.endRow && range.startCol <= merge.startCol && range.endCol >= merge.endCol
      || access[action](sheet, merge)))
  const styles = new Map<string, RevisionStyleChange[]>()
  const changesFor = (ids: NonNullable<WorkbookRevisionEntry['cellStyles']>) => {
    const key = `${ids.before}:${ids.after}`
    const previous = restoredWorkbookRevisionStyle(workbook, ids.before), next = restoredWorkbookRevisionStyle(workbook, ids.after)
    if (!previous || !next) return undefined
    if (!styles.has(key)) styles.set(key, revisionStyleChanges(previous, next))
    return styles.get(key)?.map(change => ({ ...change }))
  }
  for (const entry of source.entries) {
    const sheet = entry.nativeSheetId === undefined ? undefined : sheets.get(bindings.get(entry.nativeSheetId) ?? '')
    const moved = entry.kind === 'rm' ? entry.cellMove : undefined
    const movedSource = moved && sheets.get(bindings.get(moved.sourceNativeSheetId) ?? '')
    const moveSourceRange = moved?.locationsCurrent && movedSource && workbookReviewMoveRange(moved.source) ? currentCellRange(movedSource, moved.source) : undefined
    const moveDestinationRange = moved?.locationsCurrent && sheet && workbookReviewMoveRange(moved.destination) ? currentCellRange(sheet, moved.destination) : undefined
    const sourceLocation = moveSourceRange && movedSource && movedSource.visible !== false
      && canNativeRangeSelect(workbook, movedSource, moveSourceRange)
      ? { sheetId: movedSource.id, range: { ...moveSourceRange } } : undefined
    const moveTargets = moveSourceRange && moveDestinationRange && movedSource && sheet ? {
      sourceSheetId: movedSource.id, source: moveSourceRange, destinationSheetId: sheet.id, destination: moveDestinationRange,
    } : undefined
    const target = workbookRevisionTarget(entry)
    const axis = workbookRevisionAxisEdit(entry)
    const cellRange = sheet && target ? currentCellRange(sheet, target.range) : undefined
    const scope = cellRange ?? moveDestinationRange ?? (sheet && axis ? axisRange(sheet, axis, entry.rowColumn?.currentInterval, false) : undefined)
    const liveRange = cellRange ?? moveDestinationRange ?? (sheet && axis ? axisRange(sheet, axis, entry.rowColumn?.currentInterval, true) : undefined)
    if (sheet ? !permitted('canView', sheet, scope) : !workbook.sheets.every(sheet => access.canView(sheet))) continue
    if (moved && (movedSource ? !permitted('canView', movedSource, moveSourceRange) : !workbook.sheets.every(sheet => access.canView(sheet)))) continue
    const owner = cellRange && sheet?.mergedRanges.find(merge => sheetRangesIntersect(merge, cellRange))
    const hideFormula = !sheet || (cellRange ? nativeFormulaHidden(workbook, sheet, cellRange.startRow, cellRange.startCol)
      || !!owner && nativeFormulaHidden(workbook, sheet, owner.startRow, owner.startCol)
      : !!entry.before?.formula || !!entry.after?.formula || sheet.nativeProtection?.flags.sheet
        && entry.rowColumn?.removedCells?.some(({ cell }) => cell.formula))
    const redact = (cell?: WorkbookRevisionCell) => cell && hideFormula && cell.formula
      ? { value: cell.value, dataType: cell.dataType } : cell && { ...cell }
    const reviewed = decisions.get(decisionKey(entry)) ?? entry.reviewed
    const canAccept = !locked && !reviewed && !!sheet && permitted('canEdit', sheet, scope)
      && (!moved || !!movedSource && permitted('canEdit', movedSource, moveSourceRange))
    const rename = entry.sheetRename
    const canRestoreName = entry.canReject && !!sheet && !!rename && sheet.name === rename.currentName
      && workbook.nativeProtection?.flags.structure !== true && validateSheetName(rename.previousName, workbook.sheets, sheet.id).valid
    const canRestoreMove = canAccept && entry.canReject && !!moveTargets && !!movedSource && !!sheet
      && !movedSource.metadata?.officeAxisIdentity && !sheet.metadata?.officeAxisIdentity
      && workbookRevisionMoveCanReturn(movedSource, moveTargets)
      // A cut expands to entire merges. Do not offer a restore if that would
      // include another cell outside the recorded destination.
      && !sheet.mergedRanges.some(merge => sheetRangesIntersect(moveTargets.destination, merge)
        && (merge.startRow < moveTargets.destination.startRow || merge.endRow > moveTargets.destination.endRow
          || merge.startCol < moveTargets.destination.startCol || merge.endCol > moveTargets.destination.endCol))
      && !overlapsArray(sheet, moveTargets.destination, 'whole')
      && !(movedSource === sheet ? subtractSheetCommandRange(moveTargets.source, moveTargets.destination) : [moveTargets.source])
        .some(range => overlapsArray(movedSource, range))
    const canReject = canAccept && !!sheet && (canRestoreName || canRestoreMove || (axis
      ? canRestoreAxis(entry, workbook, sheet, axis, access) && (axis.kind === 'insert' ? canInsertAxis(sheet, axis) : !!scope && !overlapsArray(sheet, scope))
      : !hideFormula && !!target && canRestoreCell(entry, workbook, sheet, target) && !overlapsArray(sheet, target.range, 'anchor')))
    rows.push({ ...entry, before: redact(entry.before), after: redact(entry.after),
      cellStyles: entry.cellStyles && { ...entry.cellStyles },
      ...(entry.cellStyles ? { styleChanges: changesFor(entry.cellStyles) } : {}),
      sheetRename: rename && { ...rename },
      rowColumn: entry.rowColumn && { ...entry.rowColumn,
        currentInterval: entry.rowColumn.currentInterval && { ...entry.rowColumn.currentInterval },
        removedCells: entry.rowColumn.removedCells?.map(value => ({ ...value, cell: redact(value.cell)! })) },
      cellMove: moved && { ...moved, source: { ...moved.source }, destination: { ...moved.destination } },
      sheetId: sheet?.id, sheetName: sheet?.name, sourceSheetName: movedSource?.name, moveTargets, reviewed, canAccept, liveRange,
      canLocate: !!sheet && sheet.visible !== false && !!liveRange && canNativeRangeSelect(workbook, sheet, liveRange),
      ...(moved ? { canLocateSource: !!sourceLocation, sourceLocation } : {}),
      canReject })
  }
  return rows.reverse()
}

export function appendWorkbookRevisionDecision(workbook: WorkbookModel, entry: WorkbookRevisionRow, action: WorkbookRevisionAction, actor: string): void {
  const source = sourceOf(workbook)
  if (!source) throw new Error('找不到工作簿修订记录。')
  const decision: WorkbookRevisionDecision = {
    logId: entry.logId, revisionId: entry.revisionId, action, actor,
    guid: `{${crypto.randomUUID().toUpperCase()}}`, dateTime: new Date().toISOString(),
  }
  workbook.metadata = { ...workbook.metadata, nativeWorkbookRevisions: {
    ...source, decisions: [...source.decisions ?? [], decision],
  } }
}
