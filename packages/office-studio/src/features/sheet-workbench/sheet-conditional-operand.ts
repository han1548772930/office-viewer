import { scanFormulaReferenceAreas } from '../formula/formula-reference-areas.ts'
import type { GridRange } from '../../rendering/spreadsheet/layout.ts'
import { sheetFormulaPickedAddress, sheetFormulaReferenceGuides, sheetFormulaReferenceSlot } from './sheet-formula-reference-pick.ts'

/** A stored expression may omit the leading =. Expose offsets in the editor's original text. */
export function conditionalOperand(text: string, start: number, end: number) {
  const prefix = text.startsWith('=') ? '' : '='
  const formula = prefix + text
  const references = scanFormulaReferenceAreas(formula)
  const slot = sheetFormulaReferenceSlot(formula, { start: start + prefix.length, end: end + prefix.length }, references)
  if (!slot || slot.previous?.qualifier || slot.previous?.endQualifier || slot.previous?.external || slot.previous?.threeDimensional) return
  const from = slot.start - prefix.length, to = slot.end - prefix.length
  const guides = sheetFormulaReferenceGuides(references, { name: '', rowCount: 1_048_576, columnCount: 16_384 })
  return {
    guides, replacing: slot.start,
    replace(range: GridRange) {
      const address = sheetFormulaPickedAddress(range, slot.previous)
      const before = text === '' ? '=' : text.slice(0, from)
      return { value: before + address + text.slice(to), caret: before.length + address.length }
    },
  }
}

export interface ConditionalOperandSession {
  input: HTMLInputElement
  operand: NonNullable<ReturnType<typeof conditionalOperand>>
  current(): boolean
  accept(range: GridRange): void
}
