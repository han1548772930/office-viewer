import type { ExcelCellView, ExcelSheetView } from '../../services/excelViewAdapter.ts'
import { presentSheetCellNumber } from '../sheet-workbench/sheet-number-presentation.ts'
import { canViewProtectedRanges, canViewWorksheetProtection } from '../sheet-protection/range-protection.ts'

export type SheetFindBy = 'value' | 'formula'
export type SheetFindDirection = 'row' | 'column'
export type SheetFindScope = 'sheet' | 'workbook'

export interface SheetFindQuery {
  text: string
  replacement: string
  findBy: SheetFindBy
  direction: SheetFindDirection
  scope: SheetFindScope
  caseSensitive: boolean
  wholeCell: boolean
}

export interface SheetFindMatch {
  sheetId: string
  key: string
  replaceable: boolean
  formula: boolean
}

export interface SheetFindReplacePatch extends SheetFindMatch {
  cell: ExcelCellView
}

export interface SheetFindPresentation { date1904?: boolean; region?: string; userId?: string }
export interface SheetFindRange { startRow: number; endRow: number; startColumn: number; endColumn: number }

export interface SheetFindRequest {
  sheets: readonly ExcelSheetView[]
  activeSheetId: string
  query: SheetFindQuery
  ranges?: readonly SheetFindRange[]
  searchInSelection?: boolean
  presentation?: SheetFindPresentation
}

export interface SheetFindCandidate {
  sheetId: string; key: string; formula: boolean; row: number; column: number; sheetIndex: number
  raw: string; visible?: string
}

export interface OrderedSheetFindMatch {
  target: SheetFindMatch
  row: number; column: number; sheetIndex: number
}

export function findSheetMatches(
  sheets: readonly ExcelSheetView[],
  activeSheetId: string,
  query: SheetFindQuery,
  selectedRanges: readonly SheetFindRange[] = [],
  searchInSelection = selectedRanges.some(range => range.startRow !== range.endRow || range.startColumn !== range.endColumn),
  presentation: SheetFindPresentation = {},
): SheetFindMatch[] {
  const text = foldSheetFindText(query.text, query.caseSensitive)
  if (!text) return []
  const matches: OrderedSheetFindMatch[] = []
  const read = { sheets, activeSheetId, query, ranges: selectedRanges, searchInSelection, presentation }
  for (const candidate of readSheetFindCandidates(read)) {
    if (!candidate) continue
    const match = findCandidateMatch(candidate, text, query)
    if (match) matches.push(match)
  }
  return matches.sort((left, right) => compareSheetFindMatches(left, right, query.direction)).map(match => match.target)
}

/** Each iteration represents one visited sparse cell, including filtered or restricted coordinates. */
export function* readSheetFindCandidates(request: SheetFindRequest): Generator<SheetFindCandidate | undefined> {
  const { sheets, activeSheetId, query, presentation = {}, ranges = [], searchInSelection } = request
  if (query.scope === 'sheet' && searchInSelection && !ranges.length) return
  const selection = query.scope === 'sheet' && searchInSelection ? ranges : []
  for (const [sheetIndex, sheet] of sheets.entries()) {
    if (sheet.visible === false || query.scope === 'sheet' && sheet.id !== activeSheetId
      || presentation.userId !== undefined && !canViewWorksheetProtection(sheet, presentation.userId)) continue
    const filteredRows = new Set(sheet.filteredRows ?? [])
    const merges = (sheet.merges ?? []).flatMap(value => {
      const [first, last] = value.split(':')
      const start = first && parseKey(first), end = last && parseKey(last)
      return start && end ? [{ startRow: start.row, endRow: end.row, startCol: start.column, endCol: end.column }] : []
    })
    for (const key in sheet.cells) {
      if (!Object.hasOwn(sheet.cells, key)) continue
      const address = parseKey(key)
      if (!address || filteredRows.has(address.row) || !inRanges(address, selection)) { yield undefined; continue }
      const { row, column } = address
      const merge = merges.find(scope => row >= scope.startRow && row <= scope.endRow && column >= scope.startCol && column <= scope.endCol)
      const range = merge ?? { startRow: row, endRow: row, startCol: column, endCol: column }
      if (merge && (row !== merge.startRow || column !== merge.startCol)
        || presentation.userId !== undefined && !canViewProtectedRanges(sheet, [range], presentation.userId)) {
        yield undefined
        continue
      }
      const cell = sheet.cells[key]
      if (!cell) { yield undefined; continue }
      const formula = Boolean(cell.formula)
      const authored = query.findBy === 'formula'
        ? cell.formula ?? ''
        : formula ? findFormulaResult(cell) : rawCellValue(cell)
      const raw = foldSheetFindText(authored, query.caseSensitive)
      const display = query.findBy === 'value' && (!formula || authored)
        ? presentSheetCellNumber(cell, sheet.date1904 ?? presentation.date1904, presentation.region).text : undefined
      const visible = display && display !== cell.formula ? foldSheetFindText(display, query.caseSensitive) : undefined
      yield { sheetId: sheet.id, key, formula, row, column, sheetIndex, raw, ...(visible && visible !== raw ? { visible } : {}) }
    }
  }
}

export function foldSheetFindText(value: string, caseSensitive: boolean): string {
  return caseSensitive ? value : value.toLocaleLowerCase()
}

export function findCandidateMatch(candidate: SheetFindCandidate, text: string, query: SheetFindQuery): OrderedSheetFindMatch | undefined {
  const matches = (value: string) => query.wholeCell ? value === text : value.includes(text)
  const raw = matches(candidate.raw)
  return raw || candidate.visible !== undefined && matches(candidate.visible) ? sheetFindMatch(candidate, raw, query.findBy) : undefined
}

export function sheetFindMatch(candidate: SheetFindCandidate, rawHit: boolean, findBy: SheetFindBy): OrderedSheetFindMatch {
  const { row, column, sheetIndex, sheetId, key, formula } = candidate
  return { row, column, sheetIndex, target: { sheetId, key, formula, replaceable: findBy === 'formula' ? formula : !formula && rawHit } }
}

export function compareSheetFindMatches(left: OrderedSheetFindMatch, right: OrderedSheetFindMatch, direction: SheetFindDirection): number {
  const sheetOrder = left.sheetIndex - right.sheetIndex
  return sheetOrder || (direction === 'row'
    ? left.row - right.row || left.column - right.column : left.column - right.column || left.row - right.row)
}

export function nextSheetMatchIndex(
  matches: readonly SheetFindMatch[],
  sheetId: string,
  key: string,
  direction: 1 | -1,
  findDirection: SheetFindDirection = 'row',
  sheetOrder: readonly string[] = [...new Set(matches.map(match => match.sheetId))],
): number {
  if (!matches.length) return -1
  const order = new Map(sheetOrder.map((id, index) => [id, index]))
  const point = parseKey(key), sheetIndex = order.get(sheetId)
  if (sheetIndex === undefined) return direction === 1 ? 0 : matches.length - 1
  const index = findInsertionPoint(matches, match => {
    const distance = (order.get(match.sheetId) ?? -1) - sheetIndex
    if (distance || !point) return distance < 0 || distance === 0 && direction === 1
    const address = parseKey(match.key)!
    const comparison = findDirection === 'row'
      ? address.row - point.row || address.column - point.column
      : address.column - point.column || address.row - point.row
    return comparison < 0 || comparison === 0 && direction === 1
  })
  return (index + (direction === 1 ? 0 : -1) + matches.length) % matches.length
}

/** Canvas queries visit only the visible cells, even for a workbook-wide result list. */
export function sheetFindIndexReader(matches: readonly SheetFindMatch[], sheetId: string, findDirection: SheetFindDirection,
  sheetOrder: readonly string[]): ((key: string) => number) | undefined {
  if (!matches.length) return undefined
  const order = new Map(sheetOrder.map((id, index) => [id, index]))
  const sheetIndex = order.get(sheetId)
  if (sheetIndex === undefined) return undefined
  const first = findInsertionPoint(matches, match => (order.get(match.sheetId) ?? -1) < sheetIndex)
  const last = findInsertionPoint(matches, match => (order.get(match.sheetId) ?? -1) <= sheetIndex, first)
  if (last === first) return undefined
  return key => {
    const point = parseKey(key)
    if (!point) return -1
    const index = findInsertionPoint(matches, match => {
      const address = parseKey(match.key)!
      const comparison = findDirection === 'row'
        ? address.row - point.row || address.column - point.column
        : address.column - point.column || address.row - point.row
      return comparison < 0
    }, first, last)
    return index < last && matches[index]?.key === key ? index : -1
  }
}

function findInsertionPoint(matches: readonly SheetFindMatch[], comesBefore: (match: SheetFindMatch) => boolean,
  low = 0, high = matches.length): number {
  while (low < high) {
    const middle = low + Math.floor((high - low) / 2)
    if (comesBefore(matches[middle]!)) low = middle + 1
    else high = middle
  }
  return low
}

export function createSheetReplacePatches(
  sheets: readonly ExcelSheetView[],
  matches: readonly SheetFindMatch[],
  query: SheetFindQuery,
  replaceAll: boolean,
  selectedIndex: number,
): SheetFindReplacePatch[] {
  const targets = replaceAll
    ? matches.filter(match => match.replaceable)
    : selectedIndex >= 0 && matches[selectedIndex]?.replaceable ? [matches[selectedIndex]!] : []
  const patches: SheetFindReplacePatch[] = []
  const text = query.caseSensitive ? query.text : query.text.toLocaleLowerCase()
  if (!text) return patches
  for (const match of targets) {
    const cell = sheets.find(sheet => sheet.id === match.sheetId)?.cells[match.key]
    if (!cell) continue
    if (query.findBy === 'formula') {
      const original = cell.formula ?? ''
      if (!matchesText(original, text, query.caseSensitive, query.wholeCell)) continue
      const formula = replaceText(original, query)
      if (formula === original) continue
      patches.push({ ...match, cell: { ...cell, formula, value: '', cachedValue: undefined, rawValue: undefined, displayValue: undefined } })
      continue
    }
    const source = rawCellValue(cell)
    if (cell.formula || !matchesText(source, text, query.caseSensitive, query.wholeCell)) continue
    const replaced = replaceText(source, query)
    if (replaced === source) continue
    patches.push({ ...match, cell: { ...cell, value: replaced, rawValue: replaced, displayValue: undefined } })
  }
  return patches
}

function replaceText(value: string, query: SheetFindQuery): string {
  if (query.wholeCell) return query.replacement
  const source = query.caseSensitive ? value : value.toLocaleLowerCase()
  const needle = query.caseSensitive ? query.text : query.text.toLocaleLowerCase()
  const pieces: string[] = []
  let cursor = 0
  while (cursor < value.length) {
    const index = source.indexOf(needle, cursor)
    if (index < 0) break
    pieces.push(value.slice(cursor, index), query.replacement)
    cursor = index + query.text.length
  }
  pieces.push(value.slice(cursor))
  return pieces.join('')
}

function rawCellValue(cell: ExcelCellView): string {
  if (cell.rawValue !== undefined && cell.rawValue !== null) return String(cell.rawValue)
  return cell.value
}

function findFormulaResult(cell: ExcelCellView): string {
  if (cell.rawValue !== undefined && cell.rawValue !== null) return String(cell.rawValue)
  const display = cell.cachedValue ?? cell.displayValue ?? ''
  return display === cell.formula ? '' : display
}

function matchesText(value: string, text: string, caseSensitive: boolean, wholeCell: boolean): boolean {
  const candidate = caseSensitive ? value : value.toLocaleLowerCase()
  return wholeCell ? candidate === text : candidate.includes(text)
}

function parseKey(key: string): { row: number; column: number } | undefined {
  const match = /^([A-Z]+)(\d+)$/i.exec(key)
  if (!match) return undefined
  let column = 0
  for (const letter of match[1]!.toUpperCase()) column = column * 26 + letter.charCodeAt(0) - 64
  return { row: Number(match[2]) - 1, column: column - 1 }
}

function inRanges(address: { row: number; column: number }, ranges: readonly SheetFindRange[]): boolean {
  return !ranges.length || ranges.some(range => address.row >= range.startRow && address.row <= range.endRow
    && address.column >= range.startColumn && address.column <= range.endColumn)
}
