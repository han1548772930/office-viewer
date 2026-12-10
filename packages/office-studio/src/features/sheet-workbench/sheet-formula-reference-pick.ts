import type { GridRange } from '../../rendering/spreadsheet/layout'
import { formatFormulaSheetQualifier, scanFormulaReferenceAreas, type FormulaReferenceArea, type FormulaReferenceAreaSpan } from '../formula/formula-reference-areas.ts'
import { columnLabel } from './sheet-workbench.ts'

type TextBounds = { start: number; end: number }
type SheetBounds = { name: string; rowCount: number; columnCount: number }
export interface SheetFormulaReferenceSlot extends TextBounds { previous?: FormulaReferenceArea }
export interface SheetFormulaReferenceGuide { source: number; range: GridRange }
export interface SheetFormulaReferenceCanvasState {
  owner: string
  guides: readonly SheetFormulaReferenceGuide[]
  replacing: number
  canSelect?: (range: GridRange) => boolean
  /** Range selectors may update their form during a gesture; formula inputs
   * continue to accept only the final formula-reference event. */
  onPreview?: (range: GridRange) => void
}
export interface SheetFunctionReferenceRequest extends TextBounds { id: number; text: string; composing: boolean }
export interface SheetFunctionReferenceResult { id: number; text: string; caret: number; sequence: number }

/** A parameter editor shares the same operand/reference rules as the cell formula editor. */
export function sheetFunctionReferenceSlot(request: SheetFunctionReferenceRequest): SheetFormulaReferenceSlot | undefined {
  if (request.composing) return undefined
  const slot = sheetFormulaReferenceSlot(`=${request.text}`, { start: request.start + 1, end: request.end + 1 })
  if (slot) return { ...slot, start: slot.start - 1, end: slot.end - 1 }
  // The explicit parameter selector may replace a complete scalar/expression as well.
  if (request.start === 0 && request.end === request.text.length) return { start: 0, end: request.end }
  return undefined
}

export function sheetFunctionPickedReference(request: SheetFunctionReferenceRequest, range: GridRange,
  peerName?: string, absolute = false): Omit<SheetFunctionReferenceResult, 'sequence'> | undefined {
  const slot = sheetFunctionReferenceSlot(request)
  if (!slot) return undefined
  const text = sheetFormulaPickedAddress(range, slot.previous, peerName, absolute)
  return { id: request.id, text: request.text.slice(0, slot.start) + text + request.text.slice(slot.end), caret: slot.start + text.length }
}

function outsideLiteral(formula: string, end: number): boolean {
  let quote = '', brackets = 0, arrays = 0
  for (let index = 1; index < end; index++) {
    const char = formula[index]!
    if (quote) {
      if (char !== quote) continue
      if (formula[index + 1] === quote) index++
      else quote = ''
      continue
    }
    if (!brackets && (char === '"' || char === "'")) quote = char
    else if (char === '[') brackets++
    else if (char === ']') brackets = Math.max(0, brackets - 1)
    else if (!brackets && char === '{') arrays++
    else if (!brackets && char === '}') arrays = Math.max(0, arrays - 1)
  }
  return !quote && !brackets && !arrays
}

/** Only replace a reference token, or insert at a position expecting an operand. */
export function sheetFormulaReferenceSlot(formula: string, selection: TextBounds,
  references: readonly FormulaReferenceAreaSpan[] = scanFormulaReferenceAreas(formula)): SheetFormulaReferenceSlot | undefined {
  const { start, end } = selection
  if (!formula.startsWith('=') || start < 1 || end < start || end > formula.length) return undefined
  const span = references.find(span => span.start === start && span.end === end
    || start === end && span.start <= start && start <= span.end)
  if (span && outsideLiteral(formula, span.start)) return { start: span.start, end: span.end, previous: span.area }
  if (start !== end || !outsideLiteral(formula, start)) return undefined
  const left = formula.slice(0, start).trimEnd().at(-1), right = formula.slice(start).trimStart()[0]
  if (left && '=+-*/^&<>,;('.includes(left) && (!right || '),;+-*/^&<>=:'.includes(right))) return { start, end }
  return undefined
}

export function sheetFormulaReferenceGuides(references: readonly FormulaReferenceAreaSpan[], sheet: SheetBounds,
  formulaSheetName = sheet.name): SheetFormulaReferenceGuide[] {
  const displayedName = sheet.name.toLowerCase()
  const local = (name: string) => name.toLowerCase() === displayedName
  const result: SheetFormulaReferenceGuide[] = []
  for (const { area, start } of references) {
    const firstSheet = area.sheetName ?? formulaSheetName
    if (area.external || area.threeDimensional || !local(firstSheet) || !local(area.endSheetName ?? firstSheet)) continue
    const wholeRow = area.kind === 'wholeRow', wholeColumn = area.kind === 'wholeColumn'
    const range: GridRange = {
      startRow: wholeColumn ? 0 : Math.min(area.startRow, area.endRow), endRow: wholeColumn ? sheet.rowCount - 1 : Math.max(area.startRow, area.endRow),
      startColumn: wholeRow ? 0 : Math.min(area.startColumn, area.endColumn), endColumn: wholeRow ? sheet.columnCount - 1 : Math.max(area.startColumn, area.endColumn),
      rangeType: wholeRow ? 1 : wholeColumn ? 2 : 0,
    }
    if (range.endRow >= sheet.rowCount || range.endColumn >= sheet.columnCount) continue
    result.push({ source: start, range })
  }
  return result
}

/** Only a peer sheet needs a qualifier; preserve absolute row and column markers. */
export function sheetFormulaPickedAddress(range: GridRange, previous?: FormulaReferenceArea, peerName?: string, absolute = false): string {
  const prefix = peerName === undefined ? '' : formatFormulaSheetQualifier(peerName)
  const row = (index: number, absolute?: boolean) => `${absolute ? '$' : ''}${index + 1}`
  const column = (index: number, absolute?: boolean) => `${absolute ? '$' : ''}${columnLabel(index)}`
  const startRow = row(range.startRow, previous?.absoluteStartRow ?? absolute)
  const endRow = row(range.endRow, (previous?.kind === 'cell' ? previous.absoluteStartRow : previous?.absoluteEndRow) ?? absolute)
  const startColumn = column(range.startColumn, previous?.absoluteStartColumn ?? absolute)
  const endColumn = column(range.endColumn, (previous?.kind === 'cell' ? previous.absoluteStartColumn : previous?.absoluteEndColumn) ?? absolute)
  if (range.rangeType === 1) return `${prefix}${startRow}:${endRow}`
  if (range.rangeType === 2) return `${prefix}${startColumn}:${endColumn}`
  if (range.startRow === range.endRow && range.startColumn === range.endColumn) return prefix + startColumn + startRow
  return `${prefix}${startColumn}${startRow}:${endColumn}${endRow}`
}
