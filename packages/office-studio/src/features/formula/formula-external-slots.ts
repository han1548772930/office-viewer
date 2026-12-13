import type { FormulaNode } from './formula-types.ts'
import { readFormulaStructuredSpecifier } from './formula-structured-references.ts'
import { workbookLinkQualifier } from '../../domain/sheet-external-links.ts'
import { mapFormulaSheetQualifiers } from './formula-reference-areas.ts'

function quotedEnd(source: string, start: number, delimiter: string): number {
  let end = start + 1
  while (end < source.length) {
    if (source[end++] !== delimiter) continue
    if (source[end] === delimiter) { end++; continue }
    return end
  }
  return end
}

/** Only concatenate authored strings. A variable or a call must not be
 * evaluated while collecting dependencies or preparing a clipboard receipt. */
export function staticIndirectText(node: FormulaNode | undefined): string | undefined {
  if (!node) return
  const stack = [node], pieces: string[] = []
  while (stack.length) {
    const part = stack.pop()!
    if (part.kind === 'literal' && typeof part.value === 'string') pieces.push(part.value)
    else if (part.kind === 'binary' && part.operator === '&') stack.push(part.right, part.left)
    else return
  }
  return pieces.join('')
}

interface Piece { start: number; end: number; text: string }
function indirectPieces(source: string, index: number): Piece[] | undefined {
  const pieces: Piece[] = []
  let depth = 0, operand = true
  while (index < source.length) {
    const ch = source[index]!
    if (/\s/u.test(ch)) { index++; continue }
    if (operand) {
      if (ch === '(') { depth++; index++; continue }
      if (ch !== '"') return
      const end = quotedEnd(source, index, '"')
      if (source[end - 1] !== '"') return
      pieces.push({ start: index, end, text: source.slice(index + 1, end - 1).replace(/""/gu, '"') })
      index = end; operand = false
    } else if (ch === '&') { index++; operand = true }
    else if (ch === ')' && depth) { depth--; index++ }
    else return !depth && /[,;)]/u.test(ch) ? pieces : undefined
  }
}

// Keep parentheses, spacing, ampersands and unrelated strings intact. Slot
// numbers can be split across several literals or change their digit count.
function mapIndirectLiterals(source: string, transform: (input: string) => string): string {
  const candidates = /(?:_xlfn\.)?INDIRECT\s*\(\s*/iyu
  const patches: Piece[] = []
  for (let index = 0; index < source.length;) {
    const character = source[index]!
    if (character === '"' || character === "'") { index = quotedEnd(source, index, character); continue }
    if (character === '[') { index = readFormulaStructuredSpecifier(source, index)?.end ?? source.length; continue }
    if ((character === 'i' || character === 'I' || character === '_') && !/[\p{L}\p{M}\p{N}_.\\!]/u.test(source[index - 1] ?? '')) {
      candidates.lastIndex = index
      if (candidates.test(source)) {
        const pieces = indirectPieces(source, candidates.lastIndex)
        if (pieces) {
          const input = pieces.map(piece => piece.text).join(''), changed = transform(input)
          if (changed !== input) {
            let prefix = 0, suffix = 0
            const length = Math.min(input.length, changed.length)
            while (prefix < length && input[prefix] === changed[prefix]) prefix++
            while (suffix < length - prefix && input[input.length - suffix - 1] === changed[changed.length - suffix - 1]) suffix++
            let offset = 0, inserted = false
            for (const piece of pieces) {
              const end = offset + piece.text.length
              if (end > prefix && offset < input.length - suffix || !inserted && end >= prefix && prefix === input.length - suffix) {
                const text = piece.text.slice(0, Math.max(0, prefix - offset))
                  + (inserted ? '' : changed.slice(prefix, changed.length - suffix))
                  + piece.text.slice(Math.max(0, input.length - suffix - offset))
                inserted = true
                patches.push({ ...piece, text: `"${text.replace(/"/gu, '""')}"` })
              }
              offset = end
            }
          }
          index = pieces.at(-1)!.end
          continue
        }
      }
    }
    index++
  }
  let cursor = 0, output = ''
  for (const patch of patches) { output += source.slice(cursor, patch.start) + patch.text; cursor = patch.end }
  return output + source.slice(cursor)
}

/** `undefined` keeps a slot, `null` removes it, a positive number reindexes it. */
export function mapExternalFormulaSlots(formula: string, transform: (slot: number) => number | null | undefined): string {
  const map = (source: string, indirect = false) => {
    let missing = false
    const result = mapFormulaSheetQualifiers(source, qualifier => {
      const reference = qualifier.external && workbookLinkQualifier(qualifier.sheetName)
      if (!reference) return qualifier.sheetName
      const slot = transform(reference.slot)
      if (slot === null) { missing = true; return null }
      return slot === undefined || slot === reference.slot ? qualifier.sheetName : `[${slot}]${reference.sheetName}`
    })
    // A lost R1C1 reference is one operand, not #REF! followed by the
    // remainder of the relative address or one endpoint of a range.
    return indirect && missing ? '#REF!' : result
  }
  const rewritten = map(formula)
  return /\bINDIRECT\s*\(/iu.test(rewritten) ? mapIndirectLiterals(rewritten, input => map(input, true)) : rewritten
}
