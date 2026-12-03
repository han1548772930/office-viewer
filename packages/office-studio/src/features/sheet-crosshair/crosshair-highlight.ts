import type { GridRange } from '../../rendering/spreadsheet/layout'
import { parseColor } from '../../rendering/geometry.ts'

// Fixed v1.6.0 default theme orders two intensities of the same eight slots.
// Resolve swatches from the active workbench's Antdv theme, not sheet content.
const CROSSHAIR_SWATCHES = [
  ['purple', '紫色', '#8d63c9'], ['colorError', '红色', '#dc4b4b'],
  ['colorWarning', '橙色', '#eb8037'], ['colorSuccess', '绿色', '#41a060'],
  ['colorInfo', '蓝色', '#5b8def'], ['colorPrimary', '主题色', '#1890ff'],
  ['magenta', '粉色', '#e55c9c'], ['colorTextSecondary', '灰色', '#69778c'],
] as const
export const DEFAULT_CROSSHAIR_COLOR_TOKEN = 'highlight.background.1'
export interface SheetCrosshairSwatch { token: string; label: string; color: string }

export const SHEET_CROSSHAIR_OPERATIONS = {
  toggle: 'sheet.operation.toggle-crosshair-highlight',
  enable: 'sheet.operation.enable-crosshair-highlight',
  disable: 'sheet.operation.disable-crosshair-highlight',
  setColor: 'sheet.operation.set-crosshair-highlight-color',
} as const
export type SheetCrosshairOperation = typeof SHEET_CROSSHAIR_OPERATIONS[keyof typeof SHEET_CROSSHAIR_OPERATIONS]
export interface SheetCrosshairState { readonly enabled: boolean; readonly token: string }
export const DEFAULT_SHEET_CROSSHAIR_STATE: SheetCrosshairState = Object.freeze({ enabled: false, token: DEFAULT_CROSSHAIR_COLOR_TOKEN })

/** The view state belongs to the editor instance, not the workbook or its history. */
export function applySheetCrosshairOperation(state: SheetCrosshairState, id: SheetCrosshairOperation, token?: unknown): SheetCrosshairState {
  if (id === SHEET_CROSSHAIR_OPERATIONS.setColor) {
    if (typeof token !== 'string' || !/^highlight\.background\.(?:[1-9]|1[0-6])$/.test(token)) return state
    return token === state.token && state.enabled ? state : { enabled: true, token }
  }
  const enabled = id === SHEET_CROSSHAIR_OPERATIONS.toggle ? !state.enabled : id === SHEET_CROSSHAIR_OPERATIONS.enable
  return enabled === state.enabled ? state : { ...state, enabled }
}

type CrosshairTheme = Partial<Record<(typeof CROSSHAIR_SWATCHES)[number][0], string>>
export function sheetCrosshairPalette(theme: CrosshairTheme = {}): SheetCrosshairSwatch[] {
  return [0.3, 0.15].flatMap((alpha, intensity) => CROSSHAIR_SWATCHES.map(([themeKey, label, fallback], index) => {
    const [red, green, blue] = parseColor(theme[themeKey] ?? fallback).map(channel => Math.round(channel * 255))
    return { token: `highlight.background.${index + 1 + intensity * CROSSHAIR_SWATCHES.length}`,
      label: intensity ? `浅${label}` : label, color: `rgba(${red}, ${green}, ${blue}, ${alpha})` }
  }))
}

function intersect(left: GridRange, right: GridRange): GridRange | undefined {
  const range = {
    startRow: Math.max(left.startRow, right.startRow),
    endRow: Math.min(left.endRow, right.endRow),
    startColumn: Math.max(left.startColumn, right.startColumn),
    endColumn: Math.min(left.endColumn, right.endColumn),
  }
  return range.startRow <= range.endRow && range.startColumn <= range.endColumn ? range : undefined
}

function subtract(range: GridRange, cut: GridRange): GridRange[] {
  const overlap = intersect(range, cut)
  if (!overlap) return [range]

  return [
    { ...range, endRow: overlap.startRow - 1 },
    { ...range, startRow: overlap.endRow + 1 },
    { startRow: overlap.startRow, endRow: overlap.endRow, startColumn: range.startColumn, endColumn: overlap.startColumn - 1 },
    { startRow: overlap.startRow, endRow: overlap.endRow, startColumn: overlap.endColumn + 1, endColumn: range.endColumn },
  ].filter(item => item.startRow <= item.endRow && item.startColumn <= item.endColumn)
}

function addUncovered(ranges: GridRange[], candidate: GridRange, exclusions: readonly GridRange[]): void {
  let pieces = [candidate]
  for (const exclusion of [...ranges, ...exclusions]) {
    pieces = pieces.flatMap(piece => subtract(piece, exclusion))
    if (!pieces.length) return
  }
  ranges.push(...pieces)
}

/** Creates the unselected row/column cross around ordinary cell selections. */
export function crosshairHighlightRanges(
  selections: readonly GridRange[],
  rowCount: number,
  columnCount: number,
): GridRange[] {
  if (rowCount <= 0 || columnCount <= 0) return []

  const selected = selections.filter(range =>
    (range.rangeType === undefined || range.rangeType === 0)
    && (range.startRow > 0 || range.endRow < rowCount - 1)
    && (range.startColumn > 0 || range.endColumn < columnCount - 1),
  )
  const ranges: GridRange[] = []

  for (const selection of selected) {
    const candidates: GridRange[] = [
      { startRow: selection.startRow, endRow: selection.endRow, startColumn: 0, endColumn: selection.startColumn - 1 },
      { startRow: selection.startRow, endRow: selection.endRow, startColumn: selection.endColumn + 1, endColumn: columnCount - 1 },
      { startRow: 0, endRow: selection.startRow - 1, startColumn: selection.startColumn, endColumn: selection.endColumn },
      { startRow: selection.endRow + 1, endRow: rowCount - 1, startColumn: selection.startColumn, endColumn: selection.endColumn },
    ]
    for (const candidate of candidates) {
      if (candidate.startRow <= candidate.endRow && candidate.startColumn <= candidate.endColumn) {
        addUncovered(ranges, candidate, selected)
      }
    }
  }

  return ranges
}
