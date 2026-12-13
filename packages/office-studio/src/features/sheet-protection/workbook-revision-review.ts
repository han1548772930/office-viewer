import type { CellRange, CellScalar, CellStyle, SpreadsheetSheet, WorkbookModel } from '../../domain/model.ts'
import { moveSheetClipboardFormulaReferences, type SheetClipboardMove } from '../sheet-workbench/sheet-clipboard-references.ts'
import { rewriteWorksheetFormulaReferences } from '../sheet-workbench/sheet-worksheet-references.ts'
import { projectFormulaAxisReferences, scanFormulaReferenceAreas } from '../formula/formula-reference-areas.ts'
import { nativeSheetRestriction } from '../../domain/sheet-native-protection.ts'
import { normalizeSheetCellValueType } from '../../domain/sheet-cell-value.ts'
import { cellKey, parseCellKey } from '../../services/excelViewAdapter.ts'
import { canNativeRangeSelect, nativeFormulaHidden, nativeRangeHasLocked } from './sheet-native-capabilities.ts'
import { validateSheetName } from '../sheet-workbench/sheet-workbench.ts'
import { mapSheetAxisIndex, sheetAxisMaximum, type SheetAxisEdit } from '../../domain/sheet-axis-structure.ts'
import { sheetAxisStructureAffectedRange } from '../sheet-workbench/sheet-axis-structure-command.ts'
import { revisionStyleChanges, revisionStyleMatches, type RevisionStyleChange } from './workbook-revision-style.ts'
import { resolveSheetCellStyle } from '../sheet-workbench/sheet-style-inheritance.ts'
import { currentSheetAxisInterval, matchesReviewAxisIdentities } from '../sheet-workbench/sheet-axis-identities.ts'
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
  cellPath?: Array<{ nativeSheetId: number; address: string }>
  /** Native projection of implicit references, absent in older snapshots. */
  formulaOwnerNativeSheetId?: number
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
  return { axis, kind: change.action.startsWith('insert') ? 'delete' : 'insert', start: change.currentInterval?.start ?? change.start, count: change.end - change.start + 1 }
}

type ReviewAxisEdit = NonNullable<ReturnType<typeof workbookRevisionAxisEdit>>
const decisionKey = (entry: Pick<WorkbookRevisionEntry, 'logId' | 'revisionId'>) => `${entry.logId}:${entry.revisionId}`

/** A deleted band is a gap, an inserted band is a contiguous footprint. Never
 * infer an ordering between two missing bands at the same gap. */
function projectedAxisEdit(entry: WorkbookRevisionEntry, changes: readonly ReviewAxisEdit[] = []): ReviewAxisEdit | undefined {
  const edit = workbookRevisionAxisEdit(entry), current = entry.rowColumn?.currentInterval
  if (!edit || current === null || current && current.end !== edit.start + (edit.kind === 'delete' ? edit.count - 1 : 0)) return
  const limit = sheetAxisMaximum(edit.axis)
  if (!Number.isSafeInteger(edit.start) || edit.start < 0 || edit.start + edit.count > limit) return
  for (const change of changes) {
    if (change.axis !== edit.axis || edit.start + (edit.kind === 'delete' ? edit.count - 1 : 0) < change.start) continue
    if (change.kind === 'insert') {
      if (edit.start < change.start || edit.start === change.start && edit.kind === 'insert') return
      edit.start += change.count
    } else {
      if (edit.start < change.start + change.count) return
      edit.start -= change.count
    }
    if (edit.start + edit.count > limit) return
  }
  return edit
}

/** Replay decisions, not the XML entry order. No geometry in the imported log
 * is overwritten; the projection is also used when updating saved operands. */
function returnedRevisionAxes(source: WorkbookRevisionSource) {
  const entries = new Map(source.entries?.map(entry => [decisionKey(entry), entry]))
  const axes = new Map<number, ReviewAxisEdit[]>(), invalid = new Set<number>()
  for (const decision of source.decisions ?? []) {
    if (decision.action !== 'reject') continue
    const item = entries.get(decisionKey(decision))
    if (item?.kind !== 'rrc' || item.nativeSheetId === undefined) continue
    const changes = axes.get(item.nativeSheetId) ?? []
    const edit = projectedAxisEdit(item, changes)
    if (!edit) { invalid.add(item.nativeSheetId); continue }
    changes.push(edit)
    axes.set(item.nativeSheetId, changes)
  }
  return { axes, invalid }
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
  // Older logs omit currentInterval. A deleted band still occupies only a gap
  // until restored; reserve its full width for permissions, not for navigation.
  const range = currentSheetAxisInterval(sheet, edit.axis, current ?? {
    start: edit.start, end: edit.kind === 'insert' ? edit.start : edit.start + edit.count - 1,
  })
  if (!range || location && range.start >= limit) return undefined
  const end = location ? Math.min(edit.kind === 'insert' ? range.start : range.end, limit - 1) : Math.max(range.end, range.start + edit.count - 1)
  return edit.axis === 'row' ? { startRow: range.start, endRow: end, startCol: 0, endCol: columns - 1 }
    : { startRow: 0, endRow: rows - 1, startCol: range.start, endCol: end }
}

// Protect both the band removed by the inverse and authored state that
// would fall off the last row/column when a deletion is undone.
function occupiedRevisionBand(sheet: SpreadsheetSheet, axis: 'row' | 'column', start: number, end: number, tail: boolean) {
  const row = axis === 'row'
  const inside = (index: number) => start <= index && index <= end
  const intersects = (span: { start: number; end: number }) => span.start <= end && start <= span.end
  const overlaps = (range: CellRange) => row ? range.startRow <= end && range.endRow >= start : range.startCol <= end && range.endCol >= start
  const points = row ? [sheet.rowStyles, sheet.rowHeights] : [sheet.columnStyles, sheet.columnWidths]
  const spans = row ? [sheet.rowStyleSpans, sheet.rowHeightSpans, sheet.rowHiddenSpans, sheet.rowAutoHeightSpans]
    : [sheet.columnStyleSpans, sheet.columnWidthSpans, sheet.columnHiddenSpans]
  if (points.some(map => Object.keys(map ?? {}).some(key => inside(Number(key))))
    || spans.some(list => list?.some(intersects)) || (row ? sheet.hiddenRows : sheet.hiddenColumns)?.some(inside)
    || sheet.outline?.groups.some(group => group.axis === axis && intersects(group)) || sheet.mergedRanges.some(overlaps)) return true
  const located = (item: { row: number; col: number }) => inside(row ? item.row : item.col)
  if (Object.values(sheet.cells).some(cell => located(cell) && (tail || revisionCellHasContent(cell)))
    || sheet.cellNotes?.some(located) || sheet.cellThreads?.some(located)) return true
  // Whole-column/row rules intersect almost every edit. Only block loss
  // of a complete rule area, not ordinary resizing of a surviving area.
  const lost = (range: CellRange) => row ? inside(range.startRow) && inside(range.endRow) : inside(range.startCol) && inside(range.endCol)
  return !!(sheet.conditionalFormats?.some(rule => rule.ranges.some(lost)) || sheet.dataValidations?.some(rule => rule.ranges.some(lost))
    || sheet.rangeThemeRules?.some(rule => lost(rule.range)))
}

function canRestoreAxis(entry: WorkbookRevisionEntry, workbook: WorkbookModel, sheet: SpreadsheetSheet, edit: NonNullable<ReturnType<typeof workbookRevisionAxisEdit>>, access: WorkbookReviewAccess): boolean {
  if (!entry.canReject || !Number.isSafeInteger(edit.start)
    || edit.start < 0 || edit.start + edit.count > sheetAxisMaximum(edit.axis)
    || !access.canEdit(sheet, sheetAxisStructureAffectedRange(sheet, edit))) return false
  // The native reader projects snapshots and the inverse band together.
  // A deleted band records a gap, an inserted band must retain its full width.
  const current = entry.rowColumn?.currentInterval
  if (current === null || current && (current.start !== edit.start
    || current.end !== (edit.kind === 'delete' ? edit.start + edit.count - 1 : edit.start))) return false
  const operation = edit.axis === 'row' ? edit.kind === 'insert' ? 'insertRows' : 'deleteRows'
    : edit.kind === 'insert' ? 'insertColumns' : 'deleteColumns'
  if (nativeSheetRestriction(sheet.nativeProtection, operation)) return false
  const limit = (edit.axis === 'row' ? sheet.rowCount : sheet.columnCount) ?? sheetAxisMaximum(edit.axis)
  if (edit.kind === 'insert') {
    if (edit.start > limit || edit.start + edit.count > sheetAxisMaximum(edit.axis)) return false
    const maximum = sheetAxisMaximum(edit.axis)
    if (occupiedRevisionBand(sheet, edit.axis, maximum - edit.count, maximum - 1, true)) return false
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
  return !occupiedRevisionBand(sheet, edit.axis, edit.start, last, false)
}

/** Old snapshots may contain unprojected A1 references. Only allow those
 * when the recorded operand owner agrees with the last leg of the move. */
function transportableRevision(entry: WorkbookRevisionEntry): boolean {
  const owner = entry.cellPath?.at(-1)?.nativeSheetId ?? entry.nativeSheetId
  const bound = owner !== undefined && entry.formulaOwnerNativeSheetId === owner
  // Look ahead in the original expression. Cutting a fragment just before an
  // A1 span must not turn a damaged #REF!B2 operand into a closed #REF! value.
  const literal = /"(?:[^"]|"")*"|(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?|(?:TRUE|FALSE|#(?:DIV\/0!|N\/A|NAME\?|NULL!|NUM!|REF!|VALUE!|SPILL!|CALC!|GETTING_DATA))(?=$|[\s=+*/^%&<>(),;{}-])|[\s=+*/^%&<>(),;{}-]/iy
  const call = /(?:SUM|AVERAGE|MIN|MAX|COUNT|COUNTA|ABS|ROUND|LEN|IFERROR|IFNA|IF|AND|OR|NOT|ISERROR|ISNA|ISNUMBER|ISTEXT)\s*\(/iy
  return [entry.before, entry.after].every(cell => {
    const formula = cell?.formula
    if (!formula) return true
    const references = scanFormulaReferenceAreas(formula)
    let cursor = 0, index = 0
    while (cursor < formula.length) {
      const span = references[index]
      if (span?.start === cursor) {
        const { area } = span
        if (!area.sheetName && !bound || area.external || area.threeDimensional
          || area.endSheetName && area.endSheetName.toLowerCase() !== area.sheetName?.toLowerCase()) return false
        cursor = span.end
        index++
        continue
      }
      literal.lastIndex = call.lastIndex = cursor
      if (literal.test(formula)) cursor = literal.lastIndex
      else if (call.test(formula)) cursor = call.lastIndex
      else return false
      if (span && cursor > span.start) return false
    }
    return index === references.length
  })
}

function canRestoreCell(entry: WorkbookRevisionEntry, workbook: WorkbookModel, sheet: SpreadsheetSheet, target: ReturnType<typeof workbookRevisionTarget>): boolean {
  if (!entry.canReject || !entry.before || !entry.after || !target) return false
  if (entry.cellPath?.some(point => point.nativeSheetId !== entry.nativeSheetId) && !transportableRevision(entry)) return false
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
  const decisions = new Map((source.decisions ?? []).map(decision => [decisionKey(decision), decision.action]))
  // XML supplies the individually reversible suffix. Live decisions only
  // expose its newest entry, even when the same caption occurs several times.
  const pendingRenames = new Map<number, WorkbookRevisionEntry>()
  for (const entry of source.entries) {
    if (entry.kind === 'rsnm' && entry.nativeSheetId !== undefined && entry.canReject
      && !entry.reviewed && decisions.get(decisionKey(entry)) !== 'reject') pendingRenames.set(entry.nativeSheetId, entry)
  }
  const bindings = new Map(source.sheets.map(binding => [binding.nativeId, binding.sheetKey]))
  const sheets = new Map(workbook.sheets.map(sheet => [sheet.id, sheet]))
  const { axes: returnedAxes, invalid } = returnedRevisionAxes(source)
  const nativeIds = new Map(source.sheets.map(binding => [binding.sheetKey, binding.nativeId]))
  const stable = new Set(workbook.sheets.filter(sheet => {
    const id = nativeIds.get(sheet.id)
    return id !== undefined && !invalid.has(id) && matchesReviewAxisIdentities(sheet, returnedAxes.get(id) ?? [])
  }))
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
  const selectable = (sheet: SpreadsheetSheet, range: CellRange) => canNativeRangeSelect(workbook, sheet, range)
    && sheet.mergedRanges.every(merge => !sheetRangesIntersect(merge, range) || canNativeRangeSelect(workbook, sheet, merge))
  const styles = new Map<string, RevisionStyleChange[]>()
  const changesFor = (ids: NonNullable<WorkbookRevisionEntry['cellStyles']>) => {
    const key = `${ids.before}:${ids.after}`
    const previous = restoredWorkbookRevisionStyle(workbook, ids.before), next = restoredWorkbookRevisionStyle(workbook, ids.after)
    if (!previous || !next) return undefined
    if (!styles.has(key)) styles.set(key, revisionStyleChanges(previous, next))
    return styles.get(key)?.map(change => ({ ...change }))
  }
  for (const entry of source.entries) {
    const path = entry.kind === 'rcc' ? entry.cellPath : undefined
    let sheet = entry.nativeSheetId === undefined ? undefined : sheets.get(bindings.get(entry.nativeSheetId) ?? '')
    let pathEditable = true, pathHidden = false
    if (path?.length) {
      const last = path[path.length - 1]!
      if (path[0]?.nativeSheetId !== entry.nativeSheetId || last.address !== entry.currentAddress) continue
      // Access to a pasted value alone does not grant access to its history.
      if (!path.every(point => {
        const host = sheets.get(bindings.get(point.nativeSheetId) ?? '')
        const target = workbookRevisionTarget({ ...entry, currentAddress: point.address })
        const range = host && target && currentCellRange(host, target.range)
        if (!host || !range || !permitted('canView', host, range)) return false
        pathEditable &&= permitted('canEdit', host, range)
        const owner = host.mergedRanges.find(merge => sheetRangesIntersect(merge, range))
        pathHidden ||= nativeFormulaHidden(workbook, host, range.startRow, range.startCol)
          || !!owner && nativeFormulaHidden(workbook, host, owner.startRow, owner.startCol)
        return true
      })) continue
      sheet = sheets.get(bindings.get(last.nativeSheetId) ?? '')
    }
    const moved = entry.kind === 'rm' ? entry.cellMove : undefined
    const movedSource = moved && sheets.get(bindings.get(moved.sourceNativeSheetId) ?? '')
    const moveSourceRange = moved?.locationsCurrent && movedSource && workbookReviewMoveRange(moved.source) ? currentCellRange(movedSource, moved.source) : undefined
    const moveDestinationRange = moved?.locationsCurrent && sheet && workbookReviewMoveRange(moved.destination) ? currentCellRange(sheet, moved.destination) : undefined
    const sourceLocation = moveSourceRange && movedSource && movedSource.visible !== false
      && selectable(movedSource, moveSourceRange)
      ? { sheetId: movedSource.id, range: { ...moveSourceRange } } : undefined
    const moveTargets = moveSourceRange && moveDestinationRange && movedSource && sheet ? {
      sourceSheetId: movedSource.id, source: moveSourceRange, destinationSheetId: sheet.id, destination: moveDestinationRange,
    } : undefined
    const recorded = workbookRevisionTarget(entry)
    const axis = workbookRevisionAxisEdit(entry)
    const cellRange = sheet && recorded ? currentCellRange(sheet, recorded.range) : undefined
    const target = cellRange && { row: cellRange.startRow, col: cellRange.startCol, range: cellRange }
    const adjusted = target && (target.row !== recorded?.row || target.col !== recorded?.col)
      ? cellKey(target.row, target.col) : undefined
    const scope = cellRange ?? moveDestinationRange ?? (sheet && axis ? axisRange(sheet, axis, entry.rowColumn?.currentInterval, false) : undefined)
    const liveRange = cellRange ?? moveDestinationRange ?? (sheet && axis ? axisRange(sheet, axis, entry.rowColumn?.currentInterval, true) : undefined)
    if (sheet ? !permitted('canView', sheet, scope) : !workbook.sheets.every(sheet => access.canView(sheet))) continue
    if (moved && (movedSource ? !permitted('canView', movedSource, moveSourceRange) : !workbook.sheets.every(sheet => access.canView(sheet)))) continue
    const owner = cellRange && sheet?.mergedRanges.find(merge => sheetRangesIntersect(merge, cellRange))
    const hideFormula = pathHidden || !sheet || (cellRange ? nativeFormulaHidden(workbook, sheet, cellRange.startRow, cellRange.startCol)
      || !!owner && nativeFormulaHidden(workbook, sheet, owner.startRow, owner.startCol)
      : !!entry.before?.formula || !!entry.after?.formula || sheet.nativeProtection?.flags.sheet
        && entry.rowColumn?.removedCells?.some(({ cell }) => cell.formula))
    const redact = (cell?: WorkbookRevisionCell) => cell && hideFormula && cell.formula
      ? { value: cell.value, dataType: cell.dataType } : cell && { ...cell }
    const reviewed = decisions.get(decisionKey(entry)) ?? entry.reviewed
    const canAccept = pathEditable && !locked && !reviewed && !!sheet && permitted('canEdit', sheet, scope)
      && (!moved || !!movedSource && permitted('canEdit', movedSource, moveSourceRange))
    const rename = entry.sheetRename
    const canRestoreName = entry.canReject && entry.nativeSheetId !== undefined && pendingRenames.get(entry.nativeSheetId) === entry
      && !!sheet && !!rename && sheet.name === rename.currentName
      && workbook.nativeProtection?.flags.structure !== true && validateSheetName(rename.previousName, workbook.sheets, sheet.id).valid
    const canRestoreMove = canAccept && entry.canReject && !!moveTargets && !!movedSource && !!sheet
      && stable.has(movedSource) && stable.has(sheet)
      && workbookRevisionMoveCanReturn(movedSource, moveTargets)
      // A cut expands to entire merges. Do not offer a restore if that would
      // include another cell outside the recorded destination.
      && !sheet.mergedRanges.some(merge => sheetRangesIntersect(moveTargets.destination, merge)
        && (merge.startRow < moveTargets.destination.startRow || merge.endRow > moveTargets.destination.endRow
          || merge.startCol < moveTargets.destination.startCol || merge.endCol > moveTargets.destination.endCol))
      && !overlapsArray(sheet, moveTargets.destination, 'whole')
      && !(movedSource === sheet ? subtractSheetCommandRange(moveTargets.source, moveTargets.destination) : [moveTargets.source])
        .some(range => overlapsArray(movedSource, range))
    const liveAxis = axis && entry.nativeSheetId !== undefined && !reviewed
      ? projectedAxisEdit(entry, returnedAxes.get(entry.nativeSheetId)) : undefined
    const currentInterval = liveAxis && liveAxis.start !== axis?.start
      ? { start: liveAxis.start, end: liveAxis.start + (liveAxis.kind === 'delete' ? liveAxis.count - 1 : 0) }
      : entry.rowColumn?.currentInterval
    const band = entry.rowColumn && { ...entry.rowColumn, currentInterval }
    const canReject = canAccept && !!sheet && (canRestoreName || canRestoreMove || (axis
      ? stable.has(sheet) && !!scope && !!liveAxis && canRestoreAxis({ ...entry, rowColumn: band }, workbook, sheet, liveAxis, access)
        && (liveAxis.kind === 'insert' ? canInsertAxis(sheet, liveAxis) : !overlapsArray(sheet, scope))
      : stable.has(sheet) && !hideFormula && !!target && canRestoreCell(entry, workbook, sheet, target) && !overlapsArray(sheet, target.range, 'anchor')))
    rows.push({ ...entry, before: redact(entry.before), after: redact(entry.after),
      ...(adjusted ? { currentAddress: adjusted } : {}),
      ...(path?.length ? { cellPath: path.map((point, index) => adjusted && index === path.length - 1
        ? { ...point, address: adjusted } : { ...point }) } : {}),
      cellStyles: entry.cellStyles && { ...entry.cellStyles },
      ...(entry.cellStyles ? { styleChanges: changesFor(entry.cellStyles) } : {}),
      sheetRename: rename && { ...rename },
      rowColumn: entry.rowColumn && { ...entry.rowColumn,
        currentInterval: currentInterval && { ...currentInterval },
        removedCells: entry.rowColumn.removedCells?.map(value => ({ ...value, cell: redact(value.cell)! })) },
      cellMove: moved && { ...moved, source: { ...moved.source }, destination: { ...moved.destination } },
      sheetId: sheet?.id, sheetName: sheet?.name, sourceSheetName: movedSource?.name, moveTargets, reviewed, canAccept, liveRange,
      canLocate: !!sheet && sheet.visible !== false && !!liveRange && selectable(sheet, liveRange),
      ...(moved ? { canLocateSource: !!sourceLocation, sourceLocation } : {}),
      canReject })
  }
  return rows.reverse()
}

/** A removed cell formula is stored in the coordinate space after reinserting
 * its band. Translate both footprints into that space before moving operands. */
function restoredRevisionMove(entry: WorkbookRevisionEntry, owner: string, move: SheetClipboardMove, changes?: readonly ReviewAxisEdit[]): SheetClipboardMove | undefined {
  const edit = projectedAxisEdit(entry, changes)
  if (edit?.kind !== 'insert' || entry.rowColumn?.currentInterval === null) return undefined
  const lift = (name: string, range: CellRange) => {
    if (name.toLowerCase() !== owner.toLowerCase()) return range
    const start = edit.axis === 'row' ? 'startRow' : 'startCol'
    const end = edit.axis === 'row' ? 'endRow' : 'endCol'
    if (range[end] < edit.start) return range
    if (range[start] < edit.start || range[end] + edit.count >= sheetAxisMaximum(edit.axis)) return undefined
    return { ...range, [start]: range[start] + edit.count, [end]: range[end] + edit.count }
  }
  const sourceRange = lift(move.sourceSheetName, move.sourceRange)
  const targetRange = lift(move.targetSheetName, move.targetRange)
  return sourceRange && targetRange ? { ...move, sourceRange, targetRange } : undefined
}

/** Reuse the clipboard transform for pending snapshots. The live cell was
 * already rewritten by paste, including references held outside the cut. */
function returnRevisionFormulas(entry: WorkbookRevisionEntry, owner: string | undefined, move: SheetClipboardMove | undefined, changes?: readonly ReviewAxisEdit[], afterOwner = owner): WorkbookRevisionEntry {
  const axis = entry.rowColumn
  const band = axis?.removedCells?.some(item => item.cell.formula)
  if (!entry.canReject || !band && !entry.before?.formula && !entry.after?.formula) return entry
  if (band && move && owner) move = restoredRevisionMove(entry, owner, move, changes)
  if (!owner || !move) return { ...entry, canReject: false }
  let valid = true
  const project = (snapshot: WorkbookRevisionCell | undefined) => {
    if (!snapshot?.formula) return snapshot
    for (const { area } of scanFormulaReferenceAreas(snapshot.formula)) {
      const name = (area.sheetName ?? owner).toLowerCase()
      if (area.external || area.threeDimensional || area.endSheetName && area.endSheetName.toLowerCase() !== name) {
        valid = false
        continue
      }
      const bounds = { startRow: Math.min(area.startRow, area.endRow), endRow: Math.max(area.startRow, area.endRow),
        startCol: Math.min(area.startColumn, area.endColumn), endCol: Math.max(area.startColumn, area.endColumn) }
      const from = move.sourceRange
      if (name === move.sourceSheetName.toLowerCase() && sheetRangesIntersect(bounds, from)) {
        if (bounds.startRow < from.startRow || bounds.endRow > from.endRow
          || bounds.startCol < from.startCol || bounds.endCol > from.endCol) valid = false
      } else if (name === move.targetSheetName.toLowerCase() && sheetRangesIntersect(bounds, move.targetRange)) valid = false
    }
    return { ...snapshot, formula: moveSheetClipboardFormulaReferences(snapshot.formula, owner, afterOwner, move) }
  }
  if (axis && band) {
    const removedCells = axis.removedCells?.map(item => ({ ...item, cell: project(item.cell)! }))
    return valid ? { ...entry, rowColumn: { ...axis, removedCells } } : { ...entry, canReject: false }
  }
  const before = project(entry.before), after = project(entry.after)
  return valid ? { ...entry, before, after } : { ...entry, canReject: false }
}

/** The inverse cut has already been applied to this detached candidate.
 * Preserve every prior owner for permission checks and history navigation. */
function returnRevisionCells(workbook: WorkbookModel, history: WorkbookRevisionSource, row: WorkbookRevisionRow) {
  const move = row.cellMove, targets = row.moveTargets
  if (!move?.locationsCurrent || !targets || row.nativeSheetId === undefined) return history.entries
  const { axes } = returnedRevisionAxes(history)
  const { source, destination, sourceNativeSheetId } = move
  const captions = new Map(workbook.sheets.map(sheet => [sheet.id, sheet.name]))
  const owners = new Map(history.sheets.map(binding => [binding.nativeId, captions.get(binding.sheetKey)]))
  const sourceSheetName = captions.get(targets.destinationSheetId), targetSheetName = captions.get(targets.sourceSheetId)
  const inverse = sourceSheetName && targetSheetName ? { sourceSheetId: targets.destinationSheetId, targetSheetId: targets.sourceSheetId,
    sourceSheetName, targetSheetName, sourceRange: targets.destination, targetRange: targets.source } : undefined
  return history.entries?.map(entry => {
    if (entry.nativeSheetId === undefined) return entry
    if (entry.kind === 'rrc') return returnRevisionFormulas(entry, owners.get(entry.nativeSheetId), inverse, axes.get(entry.nativeSheetId))
    if (entry.kind !== 'rcc') return entry
    const target = workbookRevisionTarget(entry)
    if (!target) return entry
    const last = entry.cellPath?.at(-1)?.nativeSheetId ?? entry.nativeSheetId
    const returning = last === row.nativeSheetId && sheetRangesIntersect(target.range, destination)
    // A legacy snapshot without a reliable owner can follow the cell, but its implicit references cannot be rebound.
    const rebindsFormula = returning && last !== sourceNativeSheetId && !transportableRevision(entry)
    const projected = rebindsFormula ? { ...entry, canReject: false }
      : returnRevisionFormulas(entry, owners.get(last), inverse, undefined, returning ? targetSheetName : owners.get(last))
    if (returning) {
      const currentAddress = cellKey(source.startRow + target.row - destination.startRow,
        source.startCol + target.col - destination.startCol)
      const path = entry.cellPath?.length ? entry.cellPath : [{ nativeSheetId: last, address: cellKey(target.row, target.col) }]
      const bound = entry.formulaOwnerNativeSheetId === last && projected.canReject && !rebindsFormula
      return { ...projected, currentAddress,
        ...(bound ? { formulaOwnerNativeSheetId: sourceNativeSheetId } : {}),
        cellPath: [...path, { nativeSheetId: sourceNativeSheetId, address: currentAddress }] }
    }
    if (last === sourceNativeSheetId && sheetRangesIntersect(target.range, source)) {
      return { ...entry, currentAddress: null, canReject: false }
    }
    return projected
  })
}

// Keep the imported geometry as the authority for permissions and movement.
// A removed cell formula lives in the grid with its own band already restored.
function returnRevisionAxis(workbook: WorkbookModel, history: WorkbookRevisionSource, row: WorkbookRevisionRow) {
  const edit = workbookRevisionAxisEdit(row)
  const captions = new Map(workbook.sheets.map(sheet => [sheet.id, sheet.name]))
  const target = row.sheetId && captions.get(row.sheetId)
  if (!edit || !target) return history.entries
  const { axes } = returnedRevisionAxes(history)
  const owners = new Map(history.sheets.map(binding => [binding.nativeId, captions.get(binding.sheetKey)]))
  return history.entries?.map(entry => {
    if (!entry.canReject || entry.reviewed || entry.nativeSheetId === undefined || entry.kind !== 'rcc' && entry.kind !== 'rrc') return entry
    const owner = owners.get(entry.cellPath?.at(-1)?.nativeSheetId ?? entry.nativeSheetId)
    if (!owner) return { ...entry, canReject: false }
    let valid = true
    let operandEdit = edit
    const project = (cell: WorkbookRevisionCell) => {
      if (!cell.formula) return cell
      const { formula, lostReference } = projectFormulaAxisReferences(cell.formula, operandEdit, owner, target)
      if (lostReference) valid = false
      return { ...cell, formula }
    }
    if (entry.kind === 'rcc') {
      const before = entry.before && project(entry.before), after = entry.after && project(entry.after)
      return valid ? { ...entry, before, after } : { ...entry, canReject: false }
    }
    const axis = entry.rowColumn, local = entry.nativeSheetId === row.nativeSheetId
    if (!axis?.removedCells?.length || decisionKey(entry) === decisionKey(row)) return entry
    const changes = axes.get(entry.nativeSheetId) ?? []
    const prior = projectedAxisEdit(entry, changes)
    if (!prior) return { ...entry, canReject: false }
    let offset: number | undefined
    if (local && prior.axis === edit.axis) {
      const next = projectedAxisEdit(entry, [...changes, edit])
      if (!next) return { ...entry, canReject: false }
      offset = next.start - prior.start
      if (edit.start > prior.start) {
        operandEdit = { ...edit, start: edit.start + prior.count }
        if (operandEdit.start + edit.count > sheetAxisMaximum(edit.axis)) return { ...entry, canReject: false }
      }
    }
    const key = edit.axis === 'row' ? 'row' : 'column'
    const removedCells = axis.removedCells.map(item => {
      const index = item[key]
      const coord = !local ? index : offset !== undefined ? index + offset
        : Number.isSafeInteger(index) && index >= 0 && index < sheetAxisMaximum(edit.axis)
          ? mapSheetAxisIndex(index, edit) : undefined
      if (coord === undefined) valid = false
      return { ...item, [key]: coord ?? index, cell: project(item.cell) }
    })
    return valid ? { ...entry, rowColumn: { ...axis, removedCells } } : { ...entry, canReject: false }
  })
}

// Pending restoration formulas refer to the live workbook. Rename only
// parsed local qualifiers, preserving strings, source XML and external names.
function returnRevisionCaption(workbook: WorkbookModel, history: WorkbookRevisionSource, row: WorkbookRevisionRow) {
  if (!row.sheetRename || !row.sheetId) return history.entries
  const change = { sheetId: row.sheetId, oldName: row.sheetRename.currentName, newName: row.sheetRename.previousName }
  const project = (cell: WorkbookRevisionCell) => cell.formula
    ? { ...cell, formula: rewriteWorksheetFormulaReferences(cell.formula, workbook, change) } : cell
  return history.entries?.map(entry => {
    if (!entry.canReject || entry.reviewed) return entry
    if (entry.kind === 'rcc' && (entry.before?.formula || entry.after?.formula)) {
      return { ...entry, before: entry.before && project(entry.before), after: entry.after && project(entry.after) }
    }
    const axis = entry.rowColumn
    if (axis?.removedCells?.some(item => item.cell.formula)) {
      return { ...entry, rowColumn: { ...axis, removedCells: axis.removedCells.map(item => ({ ...item, cell: project(item.cell) })) } }
    }
    return entry
  })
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
    ...(action === 'reject' && entry.sheetRename ? { entries: returnRevisionCaption(workbook, source, entry) } : {}),
    ...(action === 'reject' && entry.rowColumn ? { entries: returnRevisionAxis(workbook, source, entry) } : {}),
    ...(action === 'reject' && entry.cellMove ? { entries: returnRevisionCells(workbook, source, entry) } : {}),
  } }
}
