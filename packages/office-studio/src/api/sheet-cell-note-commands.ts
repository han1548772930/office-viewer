import type { HistorySavepoint } from '../platform/history/history-types'
import type { OfficeStudio } from './office-studio'
import type { CellRange, SpreadsheetSheet } from '../domain/model'
import { SHEET_CELL_NOTE_TEXT_LIMIT, normalizeSheetCellNotes, validSheetNoteAnchor, validSheetNoteCell, type SheetCellNote } from '../domain/sheet-cell-notes'
import { cloneModel } from '../domain/serialization'
import { sheetCellCommentAt } from '../domain/sheet-cell-threads'
import { assertNativeSheetOperation } from '../features/sheet-protection/sheet-native-capabilities'
import { readChartSheet } from '../features/charts/chart-sheet-model'

export const SHEET_CELL_NOTE_COMMANDS = {
  open: 'sheet.operation.open-cell-note', read: 'sheet.operation.read-cell-note',
  set: 'sheet.command.set-cell-note', remove: 'sheet.command.remove-cell-note',
  toggleVisibility: 'sheet.command.toggle-note-popup',
} as const

export interface SheetCellNoteTarget {
  unitId: string; sheetId: string; row: number; col: number
  expectedRevision?: number; expectedHistoryGeneration?: number; expectedUserId?: string
}
export interface SheetCellNoteChange { text: string; visible?: boolean; anchor?: SheetCellNote['anchor'] }

// This capability lives only for the synchronous editor invocation. Public command
// payloads, listeners, snapshots and the boolean Facade return type stay unchanged.
type NoteWriteOwner = { current: () => boolean; receipt?: HistorySavepoint; started: boolean }
const noteWrites = new WeakMap<SheetCellNoteTarget, NoteWriteOwner>()
export function executeSheetCellNoteEdit(api: OfficeStudio, target: SheetCellNoteTarget, change: SheetCellNoteChange | undefined,
  current: () => boolean): 'saved' | 'stale' | 'rejected' {
  if (!current()) return 'stale'
  if (change?.anchor !== undefined && !validSheetNoteAnchor(change.anchor)) throw new TypeError('批注锚点无效。')
  const input = Object.freeze({ ...target, ...(change ? { change: Object.freeze({ ...change, ...(change.anchor ? { anchor: Object.freeze([...change.anchor]) } : {}) }) } : {}) })
  const owner: NoteWriteOwner = { current, started: false }
  noteWrites.set(input, owner)
  try {
    const command = change ? SHEET_CELL_NOTE_COMMANDS.set : SHEET_CELL_NOTE_COMMANDS.remove
    if (api.executeCommandSync<typeof input, boolean>(command, input) !== true) return 'rejected'
    const { receipt } = owner
    if (!receipt || api.isDisposed || api.currentUserId !== target.expectedUserId || receipt.unitId !== target.unitId
      || !api.getWorkbookModel(target.unitId) || target.expectedRevision === undefined || api.getWorkbookRevision(target.unitId) !== target.expectedRevision + 1) return 'stale'
    const live = api.editor.history.captureSavepoint(target.unitId)
    return live.generation === receipt.generation && live.revision === receipt.revision ? 'saved' : 'stale'
  } finally { noteWrites.delete(input) }
}

// A cancelled command and a successful read of an empty cell have different
// outcomes. Discard even a valid clone when a synchronous observer navigated.
export function readSheetCellNoteForEditor(api: OfficeStudio, target: SheetCellNoteTarget): SheetCellNote | undefined | false {
  const book = api.getWorkbookModel(target.unitId), user = api.currentUserId
  if (!book || api.isDisposed || user !== target.expectedUserId) return false
  const navigation = api.workbenchNavigationGeneration
  const selection = () => JSON.stringify(api.getSelectionState(target.unitId, target.sheetId))
  const before = selection()
  const result = api.executeCommandSync<SheetCellNoteTarget, SheetCellNote | undefined | false>(SHEET_CELL_NOTE_COMMANDS.read, target)
  if (result === false || api.isDisposed || user !== api.currentUserId || book !== api.getWorkbookModel(target.unitId)
    || navigation !== api.workbenchNavigationGeneration || before !== selection()) return false
  return result
}

type NoteOwner = (target: SheetCellNoteTarget) => boolean
const editorOwners = new WeakMap<OfficeStudio, Map<string, NoteOwner>>()
export function bindSheetCellNoteEditor(api: OfficeStudio, unitId: string, open: NoteOwner): () => void {
  let editors = editorOwners.get(api)
  if (!editors) { editors = new Map(); editorOwners.set(api, editors) }
  editors.set(unitId, open)
  return () => { if (editors.get(unitId) === open) editors.delete(unitId) }
}
export function disposeSheetCellNoteEditor(api: OfficeStudio, unitId?: string): void {
  if (unitId !== undefined) editorOwners.get(api)?.delete(unitId)
  else editorOwners.delete(api)
}

export function sheetCellNoteRange(sheet: Pick<SpreadsheetSheet, 'mergedRanges'>, row: number, col: number): CellRange {
  if (!validSheetNoteCell(row, col)) throw new RangeError('批注单元格超出工作表网格。')
  return sheet.mergedRanges.find(range => row >= range.startRow && row <= range.endRow && col >= range.startCol && col <= range.endCol)
    ?? { startRow: row, endRow: row, startCol: col, endCol: col }
}

/** Mutate only the note record, never the cell, its value or the native source XML. */
export function changeSheetCellNote(sheet: SpreadsheetSheet, range: CellRange, author: string, change?: SheetCellNoteChange,
  point = { row: range.startRow, col: range.startCol }): boolean {
  const prior = sheetCellCommentAt(sheet.cellNotes, point, range)
  const row = prior?.row ?? range.startRow, col = prior?.col ?? range.startCol
  if (change && sheet.cellThreads?.some(thread => thread.row === row && thread.col === col)) {
    throw new Error('此单元格已有线程评论，不能同时添加旧式批注。')
  }
  if (change && (typeof change.text !== 'string' || change.text.length > SHEET_CELL_NOTE_TEXT_LIMIT && change.text !== prior?.text
    || change.visible !== undefined && typeof change.visible !== 'boolean')) throw new TypeError('批注文字或显示状态无效。')
  const anchor = change?.anchor === undefined ? prior?.anchor : change.anchor
  if (change?.anchor !== undefined && !validSheetNoteAnchor(change.anchor)) throw new TypeError('批注锚点无效。')
  if (!change && !prior || change && prior && prior.text === change.text && prior.visible === (change.visible ?? prior.visible)
    && (prior.anchor === anchor || (anchor?.length === 8 && anchor.every((part, i) => part === prior.anchor?.[i])))) return false
  const records = (sheet.cellNotes ?? []).filter(note => note !== prior)
  if (change) records.push({ row, col, author: prior?.author ?? author, text: change.text, visible: change.visible ?? prior?.visible ?? false,
    ...(anchor ? { anchor } : {}), ...(prior?.nativeText && change.text === prior.text ? { nativeText: prior.nativeText } : {}) })
  sheet.cellNotes = normalizeSheetCellNotes(records)
  if (change) {
    sheet.rowCount = Math.max(sheet.rowCount ?? 0, row + 1)
    sheet.columnCount = Math.max(sheet.columnCount ?? 0, col + 1)
  }
  return true
}

export function toggleSheetCellNoteVisibility(sheet: SpreadsheetSheet, range: CellRange, point: { row: number; col: number }): boolean {
  const note = sheetCellCommentAt(sheet.cellNotes, point, range)
  if (!note) return false
  note.visible = !note.visible
  return true
}

export function captureSheetCellCommentTarget(api: OfficeStudio, target: SheetCellNoteTarget) {
  if (api.isDisposed || !target || !validSheetNoteCell(target.row, target.col)) throw new Error('批注目标已失效。')
  const { unitId, sheetId } = target, book = api.getWorkbookModel(unitId), sheet = book?.sheets.find(sheet => sheet.id === sheetId)
  if (!book || !sheet || readChartSheet(sheet)) throw new Error('批注需要存在的网格工作表。')
  const range = sheetCellNoteRange(sheet, target.row, target.col), user = api.currentUserId
  const revision = api.getWorkbookRevision(unitId), generation = api.editor.history.captureSavepoint(unitId).generation
  const check = (write: boolean) => {
    if (api.isDisposed || api.getWorkbookModel(unitId) !== book || api.currentUserId !== user || api.getWorkbookRevision(unitId) !== revision
      || api.editor.history.captureSavepoint(unitId).generation !== generation
      || target.expectedUserId !== undefined && target.expectedUserId !== user || target.expectedRevision !== undefined && target.expectedRevision !== revision
      || target.expectedHistoryGeneration !== undefined && target.expectedHistoryGeneration !== generation) throw new Error('批注期间工作表、用户或历史已改变。')
    api.assertContentReadAllowed(unitId)
    api.assertCanViewRange(unitId, sheetId, range)
    if (write) {
      api.assertContentEditAllowed(unitId)
      api.assertCanEditRange(unitId, sheetId, range)
      assertNativeSheetOperation(sheet, 'objects')
    }
  }
  return { range, sheet, book, revision, generation, user, check }
}

export function registerSheetCellNoteCommands(api: OfficeStudio): void {
  api.registerCommand(SHEET_CELL_NOTE_COMMANDS.open, (target: SheetCellNoteTarget) => {
    captureSheetCellCommentTarget(api, target).check(false)
    return editorOwners.get(api)?.get(target.unitId)?.(target) ?? false
  })
  api.registerCommand(SHEET_CELL_NOTE_COMMANDS.read, (target: SheetCellNoteTarget) => {
    const context = captureSheetCellCommentTarget(api, target)
    context.check(false)
    const note = sheetCellCommentAt(context.sheet.cellNotes, target, context.range)
    return note && cloneModel(note)
  })
  const write = (target: SheetCellNoteTarget, label: string,
    mutate: (sheet: SpreadsheetSheet, range: CellRange, user: string) => boolean) => {
    const owner = noteWrites.get(target)
    if (owner?.started) return false
    if (owner) owner.started = true
    const context = captureSheetCellCommentTarget(api, target)
    const assertCurrent = () => {
      context.check(true)
      if (owner && !owner.current()) throw new Error('批注编辑会话已失效。')
    }
    assertCurrent()
    return api.commitWorkbook(target.unitId, label, draft => {
      mutate(draft.sheets.find(sheet => sheet.id === target.sheetId)!, context.range, context.user)
    }, { expectedRevision: context.revision, expectedHistoryGeneration: context.generation, assertCurrent, recalculate: false,
      onHistoryCommitted: owner ? receipt => { owner.receipt = receipt } : undefined })
  }
  api.registerCommand(SHEET_CELL_NOTE_COMMANDS.set, (input: SheetCellNoteTarget & { change: SheetCellNoteChange }) => {
    if (!input?.change) throw new TypeError('缺少批注编辑内容。')
    return write(input, '编辑单元格批注', (sheet, range, user) => changeSheetCellNote(sheet, range, user, input.change, input))
  })
  api.registerCommand(SHEET_CELL_NOTE_COMMANDS.remove, (target: SheetCellNoteTarget) =>
    write(target, '删除单元格批注', (sheet, range, user) => changeSheetCellNote(sheet, range, user, undefined, target)))
  api.registerCommand(SHEET_CELL_NOTE_COMMANDS.toggleVisibility, (target: SheetCellNoteTarget) =>
    write(target, '显示/隐藏单元格批注', (sheet, range) => toggleSheetCellNoteVisibility(sheet, range, target)))
}
