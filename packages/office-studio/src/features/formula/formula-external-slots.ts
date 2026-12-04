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

/** Transform only a stand-alone first literal to INDIRECT. An ordinary display
 * string or an expression which builds a dynamic reference is not an address. */
function mapIndirectLiterals(source: string, transform: (input: string) => string): string {
  const candidates = /(?:_xlfn\.)?INDIRECT\s*\(\s*/iyu
  const patches: Array<{ start: number; end: number; text: string }> = []
  for (let index = 0; index < source.length;) {
    const character = source[index]!
    if (character === '"' || character === "'") { index = quotedEnd(source, index, character); continue }
    if ((character === 'i' || character === 'I' || character === '_') && !/[\p{L}\p{M}\p{N}_.\\]/u.test(source[index - 1] ?? '')) {
      candidates.lastIndex = index
      if (candidates.test(source) && source[candidates.lastIndex] === '"') {
        const start = candidates.lastIndex, end = quotedEnd(source, start, '"')
        if (source[end - 1] === '"' && /^[\s]*[,;)]/u.test(source.slice(end))) {
          const input = source.slice(start + 1, end - 1).replace(/""/gu, '"'), changed = transform(input)
          if (changed !== input) patches.push({ start, end, text: `"${changed.replace(/"/gu, '""')}"` })
        }
        index = end; continue
      }
    }
    index++
  }
  for (const patch of patches.reverse()) source = source.slice(0, patch.start) + patch.text + source.slice(patch.end)
  return source
}

/** `undefined` keeps a slot, `null` removes it, a positive number reindexes it. */
export function mapExternalFormulaSlots(formula: string, transform: (slot: number) => number | null | undefined): string {
  const map = (source: string) => mapFormulaSheetQualifiers(source, qualifier => {
    const reference = qualifier.external && workbookLinkQualifier(qualifier.sheetName)
    if (!reference) return qualifier.sheetName
    const slot = transform(reference.slot)
    return slot === null ? null : slot === undefined || slot === reference.slot ? qualifier.sheetName : `[${slot}]${reference.sheetName}`
  })
  const rewritten = map(formula)
  return /\bINDIRECT\s*\(/iu.test(rewritten) ? mapIndirectLiterals(rewritten, map) : rewritten
}
