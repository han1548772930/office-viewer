import type { CellRange, CellScalar, SpreadsheetSheet, WorkbookModel } from '../../domain/model.ts'
import { normalizeSheetCellValueType } from '../../domain/sheet-cell-value.ts'
import { parseCellKey } from '../../services/excelViewAdapter.ts'
import { nativeFormulaHidden } from './sheet-native-capabilities.ts'

export type WorkbookRevisionAction = 'accept' | 'reject'
export interface WorkbookRevisionCell {
  value: CellScalar
  formula?: string
  dataType: string
}
export interface WorkbookRevisionEntry {
  logId: string
  revisionId: number
  nativeSheetId?: number
  address?: string
  kind: string
  author: string
  dateTime: string
  before?: WorkbookRevisionCell
  after?: WorkbookRevisionCell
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
}
export interface WorkbookRevisionRow extends WorkbookRevisionEntry {
  sheetId?: string
  sheetName?: string
  canAccept: boolean
  canLocate: boolean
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

export function workbookRevisionTarget(entry: WorkbookRevisionEntry) {
  const position = entry.kind === 'rcc' && entry.address && /^[A-Z]{1,3}[1-9]\d{0,6}$/i.test(entry.address) ? parseCellKey(entry.address) : undefined
  if (!position || position.row >= 1_048_576 || position.col >= 16_384) return undefined
  const { row, col } = position
  return { row, col, range: { startRow: row, endRow: row, startCol: col, endCol: col } }
}

function canRestoreCell(entry: WorkbookRevisionEntry, sheet: SpreadsheetSheet, target: ReturnType<typeof workbookRevisionTarget>): boolean {
  if (!entry.canReject || !entry.before || !entry.after || !target || sheet.metadata?.officeAxisIdentity) return false
  const cell = sheet.cells[`${target.row}:${target.col}`]
  if (cell?.richText?.length || cell?.image || cell?.metadata?.nativeFormula || cell?.metadata?.formulaSpillOwner) return false
  if ((cell?.formula ?? undefined) !== entry.after.formula) return false
  if (entry.after.formula) return true
  return (cell?.value ?? null) === entry.after.value && (entry.after.value === null
    || (normalizeSheetCellValueType(cell?.dataType) === 'error') === (entry.after.dataType === 'error'))
}

export function workbookReviewRows(workbook: WorkbookModel, access: WorkbookReviewAccess): WorkbookRevisionRow[] {
  const source = sourceOf(workbook)
  if (!source?.entries?.length) return []
  const decisions = new Map((source.decisions ?? []).map(decision => [decision.revisionId, decision]))
  const bindings = new Map(source.sheets.map(binding => [binding.nativeId, binding.sheetKey]))
  const sheets = new Map(workbook.sheets.map(sheet => [sheet.id, sheet]))
  const locked = workbook.nativeProtection?.flags.revisions === true
  const rows: WorkbookRevisionRow[] = []
  for (const entry of source.entries) {
    const sheet = entry.nativeSheetId === undefined ? undefined : sheets.get(bindings.get(entry.nativeSheetId) ?? '')
    const target = workbookRevisionTarget(entry)
    if (sheet ? !access.canView(sheet, target?.range) : !workbook.sheets.every(sheet => access.canView(sheet))) continue
    const hideFormula = sheet && target && nativeFormulaHidden(workbook, sheet, target.row, target.col)
    const redact = (cell?: WorkbookRevisionCell) => cell && hideFormula && cell.formula
      ? { value: cell.value, dataType: cell.dataType } : cell
    const decision = decisions.get(entry.revisionId)
    const reviewed = (decision?.logId === entry.logId ? decision.action : undefined) ?? entry.reviewed
    const canAccept = !locked && !reviewed && !!sheet && access.canEdit(sheet, target?.range)
    rows.push({ ...entry, before: redact(entry.before), after: redact(entry.after),
      sheetId: sheet?.id, sheetName: sheet?.name, reviewed, canAccept,
      canLocate: !!sheet && sheet.visible !== false && !!target,
      canReject: canAccept && !hideFormula && !!sheet && canRestoreCell(entry, sheet, target) })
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
