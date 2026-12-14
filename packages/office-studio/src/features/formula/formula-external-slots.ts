import type { FormulaNode } from './formula-types.ts'
import { readFormulaStructuredSpecifier } from './formula-structured-references.ts'
import { workbookLinkQualifier } from '../../domain/sheet-external-links.ts'
import { mapFormulaSheetQualifiers, readFormulaSheetQualifier } from './formula-reference-areas.ts'
import { parseFormulaBindingExpression, readFormulaNodeSourceSpan } from './formula-parser.ts'

function quotedEnd(source: string, start: number, delimiter: string): number {
  let end = start + 1
  while (end < source.length) {
    if (source[end++] !== delimiter) continue
    if (source[end] === delimiter) { end++; continue }
    return end
  }
  return end
}

// A dynamic suffix cannot change a completed workbook + sheet qualifier.
// Require the bang before accepting a prefix. A bracketed table field alone
// is ambiguous, and an expression may supply part of the slot itself.
function indirectQualifier(prefix: string): string | undefined {
  const start = prefix.length - prefix.trimStart().length
  const qualifier = readFormulaSheetQualifier(prefix, start)
  if (qualifier?.external && !qualifier.threeDimensional && workbookLinkQualifier(qualifier.sheetName)) {
    return prefix.slice(0, qualifier.end)
  }
}

/** Only concatenate authored strings. A variable or a call must not be
 * evaluated while collecting dependencies or preparing a clipboard receipt. */
export function staticIndirectText(node: FormulaNode | undefined, captured?: (name: string) => string | undefined,
  exact = false, charge?: (size: number) => void): string | undefined {
  if (!node) return
  const stack = [node], pieces: string[] = []
  while (stack.length) {
    const part = stack.pop()!
    charge?.(1)
    if (part.kind === 'literal' && typeof part.value === 'string') pieces.push(part.value)
    else if (part.kind === 'literal' && typeof part.value === 'number' && Number.isSafeInteger(part.value)
      && part.value >= 0 && part.value < 10_000_000) pieces.push(String(part.value))
    else if (part.kind === 'binary' && part.operator === '&') stack.push(part.right, part.left)
    else {
      const value = part.kind === 'name' && !part.sheetName ? captured?.(part.name.toUpperCase()) : undefined
      if (value === undefined) return exact ? undefined : indirectQualifier(pieces.join(''))
      pieces.push(value)
    }
    if (part.kind !== 'binary') charge?.(pieces.at(-1)!.length)
  }
  return pieces.join('')
}

// A captured string can be shadowed in just one LET initializer or LAMBDA
// body. Walk the bound tree with persistent frames, including shared subtrees
// once per environment. An unknown local hides its outer value too.
type VisitAddress = (address: FormulaNode, read: (name: string) => string | undefined, charge: (size: number) => void) => void

function walkIndirectAddresses(body: FormulaNode, parameters: readonly string[],
  capture: (name: string) => string | undefined, visit: VisitAddress, exhausted: () => never) {
  interface Frame { parent?: Frame; name: string; text?: string }
  type Task = { node: FormulaNode; frame?: Frame }
  const visited = new Map<FormulaNode, Set<Frame | undefined>>()
  let nodes = 65_536, units = 0
  const charge = (size: number) => { if ((units += size) > 1_048_576) exhausted() }
  let root: Frame | undefined
  for (const name of parameters) root = { parent: root, name: name.toUpperCase() }
  const tasks: Task[] = [{ node: body, frame: root }]
  while (tasks.length) {
    if (--nodes < 0) exhausted()
    const { node, frame } = tasks.pop()!
    const seen = visited.get(node)
    if (seen?.has(frame)) continue
    if (seen) seen.add(frame)
    else visited.set(node, new Set([frame]))
    if ('externalCache' in node && node.externalCache === true) continue
    const read = (scope: Frame | undefined) => (name: string) => {
      for (let item = scope; item; item = item.parent) {
        charge(1)
        if (item.name === name) return item.text
      }
      return capture(name)
    }
    const push = (child: FormulaNode) => { tasks.push({ node: child, frame }) }
    if (node.kind === 'unary' || node.kind === 'spill') push(node.operand)
    else if (node.kind === 'binary') { push(node.right); push(node.left) }
    else if (node.kind === 'array') for (const row of node.rows) row.forEach(push)
    else if (node.kind === 'invocation') { push(node.callee); node.arguments.forEach(push) }
    else if (node.kind === 'function') {
      const args = node.arguments, last = args.length - 1
      if (node.name === 'INDIRECT' && args[0]) visit(args[0], read(frame), charge)
      const sequential = node.name === 'LET'
      if (sequential && last >= 2 && last % 2 === 0 || node.name === 'LAMBDA' && last >= 0) {
        let scope = frame
        for (let i = 0; i < last; i += sequential ? 2 : 1) {
          const local = args[i]!
          if (local.kind !== 'name' || local.sheetName) break
          const value = sequential ? args[i + 1] : undefined
          if (value) tasks.push({ node: value, frame: scope })
          const text = staticIndirectText(value, read(scope), true, charge)
          scope = { parent: scope, name: local.name.toUpperCase(), text }
        }
        tasks.push({ node: args[last]!, frame: scope })
      } else node.arguments.forEach(push)
    }
  }
}

export function visitIndirectSlots(body: FormulaNode, parameters: readonly string[],
  capture: (name: string) => string | undefined, bind: (slot: number) => void, exhausted: () => never) {
  walkIndirectAddresses(body, parameters, capture, (address, read, charge) => {
    const text = staticIndirectText(address, read, false, charge)
    if (text) mapExternalFormulaSlots(text, slot => { bind(slot); return undefined })
  }, exhausted)
}

interface Piece { start: number; end: number; text: string }

// Rebind a LET constant only at its INDIRECT use. The same name may also
// supply display text or refer to a different slot in an inner declaration.
function mappedLocalAddresses(source: string, transform: (input: string) => string): Piece[] {
  const patches: Piece[] = []
  if (!/\bLET\s*\(|&[\s(]*\d/iu.test(source)) return patches
  let root: FormulaNode
  try { root = parseFormulaBindingExpression(source) } catch { return patches }
  const offset = source.length - source.trimStart().length + Number(source.trimStart().startsWith('='))
  walkIndirectAddresses(root, [], () => undefined, (address, read, charge) => {
    const parts = [address], pieces: Piece[] = []
    let local = false, incomplete = false
    while (parts.length) {
      const part = parts.pop()!
      charge(1)
      if (part.kind === 'binary' && part.operator === '&') { parts.push(part.right, part.left); continue }
      if (part.kind !== 'name' && part.kind !== 'literal') { incomplete = true; break }
      const text = staticIndirectText(part, read, true, charge), span = readFormulaNodeSourceSpan(part)
      if (text === undefined || !span) { incomplete = true; break }
      if (part.kind === 'name' || typeof part.value === 'number') {
        // A preceding fully literal qualifier is already covered by the lexer.
        if (!local && indirectQualifier(pieces.map(piece => piece.text).join(''))) return
        local = true
      }
      pieces.push({ start: offset + span.start, end: offset + span.end, text })
    }
    if (!local || !pieces.length) return
    const text = pieces.map(piece => piece.text).join('')
    const qualifier = incomplete ? indirectQualifier(text) : text
    if (!qualifier) return
    const mapped = transform(qualifier)
    const result = mapped === '#REF!' ? mapped : mapped + text.slice(qualifier.length)
    if (result === text) return
    for (const [i, piece] of pieces.entries()) {
      patches.push({ ...piece, text: i === 0 ? `"${result.replace(/"/gu, '""')}"` : '""' })
    }
  }, () => { throw new RangeError('公式间接引用重排超出预算。') })
  return patches
}
function indirectPieces(source: string, index: number): { pieces: Piece[]; qualifier?: string } | undefined {
  const pieces: Piece[] = []
  let depth = 0, operand = true
  while (index < source.length) {
    const ch = source[index]!
    if (/\s/u.test(ch)) { index++; continue }
    if (operand) {
      if (ch === '(') { depth++; index++; continue }
      if (ch !== '"') {
        if (!pieces.length) return
        const qualifier = indirectQualifier(pieces.map(piece => piece.text).join(''))
        return qualifier ? { pieces, qualifier } : undefined
      }
      const end = quotedEnd(source, index, '"')
      if (source[end - 1] !== '"') return
      pieces.push({ start: index, end, text: source.slice(index + 1, end - 1).replace(/""/gu, '"') })
      index = end; operand = false
    } else if (ch === '&') { index++; operand = true }
    else if (ch === ')' && depth) { depth--; index++ }
    else return !depth && /[,;)]/u.test(ch) ? { pieces } : undefined
  }
}

// Keep parentheses, spacing, ampersands and unrelated strings intact. Slot
// numbers can be split across several literals or change their digit count.
function mapIndirectLiterals(source: string, transform: (input: string) => string): string {
  const candidates = /(?:_xlfn\.)?INDIRECT\s*\(\s*/iyu
  const patches = mappedLocalAddresses(source, transform)
  for (let index = 0; index < source.length;) {
    const character = source[index]!
    if (character === '"' || character === "'") { index = quotedEnd(source, index, character); continue }
    if (character === '[') { index = readFormulaStructuredSpecifier(source, index)?.end ?? source.length; continue }
    if ((character === 'i' || character === 'I' || character === '_') && !/[\p{L}\p{M}\p{N}_.\\!]/u.test(source[index - 1] ?? '')) {
      candidates.lastIndex = index
      if (candidates.test(source)) {
        const address = indirectPieces(source, candidates.lastIndex)
        if (address) {
          const { pieces, qualifier } = address
          const input = pieces.map(piece => piece.text).join('')
          const mapped = transform(qualifier ?? input)
          const changed = qualifier && mapped !== '#REF!' ? mapped + input.slice(qualifier.length) : mapped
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
  patches.sort((left, right) => left.start - right.start)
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
