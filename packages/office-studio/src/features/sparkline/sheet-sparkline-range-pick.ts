import type { GridRange } from '../../rendering/spreadsheet/layout.ts'
import type { SheetFormulaReferenceGuide } from '../sheet-workbench/sheet-formula-reference-pick.ts'
import { expandSheetMergedCommandRange } from '../sheet-workbench/sheet-range-command.ts'
import { sparklinePanelOwnerCurrent, type SparklinePanelOwner } from './sparkline-panel-state.ts'
import { parseSparklineRangeList, parseSparklineReference, sparklineRangeString } from './sparkline-reference.ts'
import { parseSparklineSourceList } from './sparkline-source.ts'

export const SparklineRangeField = { Source: 'sourceText', Target: 'targetText' } as const
export type SparklineRangeField = typeof SparklineRangeField[keyof typeof SparklineRangeField]

function parseRangeField(field: SparklineRangeField, text: string) {
  return field === SparklineRangeField.Source ? parseSparklineSourceList(text) : parseSparklineRangeList(text)
}

/** Resolve the hit on the captured sheet, including every merged cell covered by the gesture. */
export function sparklinePickAddress(owner: SparklinePanelOwner, field: SparklineRangeField, hit: GridRange, item: boolean): string | undefined {
  try {
    if (!sparklinePanelOwnerCurrent(owner)) return
    const { studio, target: { workbookId, sheetId } } = owner
    const sheet = studio.getWorkbookModel(workbookId)?.sheets.find(candidate => candidate.id === sheetId)
    if (!sheet || sheet.visible === false) return
    const range = expandSheetMergedCommandRange(sheet, hit)
    const rows = range.startRow !== range.endRow, columns = range.startCol !== range.endCol
    if (item && (field === SparklineRangeField.Target ? rows || columns : rows && columns)) return
    studio.assertCanViewWorksheet(workbookId, sheetId)
    studio.assertCanViewRange(workbookId, sheetId, range)
    if (field === SparklineRangeField.Target) studio.assertCanEditRange(workbookId, sheetId, range)
    return sparklineRangeString(range)
  } catch { return }
}

/** Preserve named sources, absolute addresses and quoted sheet names on additive selection. */
export function sparklinePickedText(text: string, address: string, append: boolean): string {
  return append && text.trim() ? `${text.trim()}; ${address}` : address
}

export function sparklinePickGuides(owner: SparklinePanelOwner, field: SparklineRangeField, text: string): SheetFormulaReferenceGuide[] {
  try {
    const sheet = owner.studio.getWorkbookModel(owner.target.workbookId)?.sheets.find(candidate => candidate.id === owner.target.sheetId)
    if (!sheet) return []
    const entries = parseRangeField(field, text)
    return entries.flatMap((entry, source) => {
      const ref = parseSparklineReference(entry)
      if (!ref || ref.sheetName !== undefined && ref.sheetName !== sheet.id && ref.sheetName.toLowerCase() !== sheet.name.toLowerCase()) return []
      const { startRow, endRow, startCol: startColumn, endCol: endColumn } = ref.range
      const range = { startRow, endRow, startColumn, endColumn }
      return sparklinePickAddress(owner, field, range, false) ? [{ source, range }] : []
    })
  } catch { return [] } // A partially typed reference has no drawable footprint yet.
}

export interface SparklineRangeRows {
  field: SparklineRangeField
  item: boolean
  rows: string[]
  active: number
}

export function sparklineRangeRows(field: SparklineRangeField, text: string, item: boolean): SparklineRangeRows {
  const state = { field, item, rows: [text], active: 0 }
  if (!item && text.trim()) {
    try { state.rows = parseRangeField(field, text) }
    catch { /* Preserve unfinished expressions verbatim for correction. */ }
  }
  return state
}

export function setSparklineRangeRow(state: SparklineRangeRows, address: string, append: boolean): SparklineRangeRows {
  const rows = [...state.rows]
  if (append && !state.item) {
    const index = rows.findIndex(row => row.trim().toUpperCase() === address.toUpperCase())
    if (index >= 0) return { ...state, active: index }
    if (rows[state.active]?.trim()) return { ...state, rows: [...rows, address], active: rows.length }
  }
  rows[state.active] = address
  return { ...state, rows }
}

export function sparklineRangeRowsText({ field, item, rows }: SparklineRangeRows): string {
  const values = rows.map(row => row.trim()).filter(Boolean)
  if (!values.length) throw new Error('请填写区域。')
  if (item && values.length !== 1) throw new Error('修改当前迷你图时只能选择一个区域。')
  for (const text of values) {
    const parsed = parseRangeField(field, text)
    if (parsed.length !== 1) throw new Error('每行只能填写一个区域或数据来源。')
    const range = item && parseSparklineReference(text)?.range
    if (range) {
      const tall = range.startRow !== range.endRow, wide = range.startCol !== range.endCol
      if (field === SparklineRangeField.Target && (tall || wide)) throw new Error('当前位置必须是单个单元格。')
      if (field === SparklineRangeField.Source && tall && wide) throw new Error('当前迷你图来源必须位于同一行或同一列。')
    }
  }
  return values.join('; ')
}
