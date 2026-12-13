import { readBareFormulaExternalName, readFormulaReferenceArea, readFormulaSheetQualifier } from './formula-reference-areas'
import { readFormulaStructuredSpecifier } from './formula-structured-references'

export interface FormulaIdentifier {
  name: string
  kind: 'name' | 'table' | 'function'
  sheetName?: string
  external: boolean
  threeDimensional: boolean
}
export interface FormulaIdentifierReplacement { name: string; sheetName: string }
interface IdentifierSpan { start: number; end: number; qualifierStart: number; identifier: FormulaIdentifier }
interface ArgumentSpan { start: number; end: number }
interface LexicalCall { name?: string; arguments: ArgumentSpan[]; argumentStart: number; end: number; brace?: true }
const identifierCharacter = (value: string | undefined): boolean => value !== undefined && /[\p{L}\p{M}\p{N}_.\\]/u.test(value)

/** Only declarations and their lexical visibility are tracked here. Reference
 * tokens remain lossless, including Office syntax not supported by evaluation. */
function excludeLexicalBindings(formula: string, spans: IdentifierSpan[], calls: LexicalCall[]): IdentifierSpan[] {
  const identifiers = new Map(spans.map(span => [span.start, span]))
  const bindings = new Map<string, ArgumentSpan[]>(), declarations = new Set<number>()
  for (const call of calls) {
    const args = call.arguments, last = args.length - 1
    if (call.name !== 'LET' && call.name !== 'LAMBDA' || last < 1) continue
    for (let index = 0; index < last; index += call.name === 'LET' ? 2 : 1) {
      const argument = args[index]!, text = formula.slice(argument.start, argument.end), name = text.trim()
      const start = argument.start + text.length - text.trimStart().length, span = identifiers.get(start)
      if (!span || span.end !== start + name.length || span.identifier.kind !== 'name' || span.identifier.sheetName) continue
      declarations.add(start)
      const visible = args[call.name === 'LET' ? index + 2 : last]
      if (!visible) continue
      const key = name.toUpperCase(), ranges = bindings.get(key) ?? []
      ranges.push({ start: visible.start, end: call.end }); bindings.set(key, ranges)
    }
  }
  // Merge nested visibility intervals once, then use binary lookup per token.
  for (const [name, ranges] of bindings) {
    ranges.sort((a, b) => a.start - b.start)
    const merged: ArgumentSpan[] = []
    for (const range of ranges) {
      const previous = merged.at(-1)
      if (previous && range.start <= previous.end) previous.end = Math.max(previous.end, range.end)
      else merged.push({ ...range })
    }
    bindings.set(name, merged)
  }
  return spans.filter(span => {
    if (span.identifier.sheetName || span.identifier.kind === 'table') return true
    if (declarations.has(span.start)) return false
    const ranges = bindings.get(span.identifier.name.toUpperCase())
    if (!ranges) return true
    let low = 0, high = ranges.length
    while (low < high) {
      const middle = (low + high) >>> 1
      if (ranges[middle]!.start <= span.start) low = middle + 1
      else high = middle
    }
    return low === 0 || span.start >= ranges[low - 1]!.end
  })
}

/** A lexical transform, not a second parser/evaluator. Strings, A1 areas and
 * structured column captions retain their exact authored text. */
function identifierSpans(formula: string): IdentifierSpan[] {
  const spans: IdentifierSpan[] = []
  const stack: LexicalCall[] = [], calls: LexicalCall[] = []
  let index = 0
  while (index < formula.length) {
    const character = formula[index]
    if (character === '(' || character === '{') {
      const preceding = spans.at(-1), name = preceding && preceding.identifier.kind === 'function'
        && !preceding.identifier.sheetName && !formula.slice(preceding.end, index).trim()
        ? preceding.identifier.name.replace(/^_xlfn\./i, '').toUpperCase() : undefined
      stack.push({ name, arguments: [], argumentStart: index + 1, end: formula.length, ...(character === '{' ? { brace: true as const } : {}) })
      index++; continue
    }
    if (character === ')' || character === '}') {
      const call = stack.at(-1)
      if (call && !!call.brace === (character === '}')) {
        stack.pop(); call.arguments.push({ start: call.argumentStart, end: index }); call.end = index
        if (call.name) calls.push(call)
      }
      index++; continue
    }
    if (character === ',' || character === ';') {
      const call = stack.at(-1)
      if (call && !call.brace) { call.arguments.push({ start: call.argumentStart, end: index }); call.argumentStart = index + 1 }
      index++; continue
    }
    if (formula[index] === '#') {
      const error = /^#(?:NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|GETTING_DATA|SPILL!|CALC!|CONNECT!|BLOCKED!|UNKNOWN!|FIELD!|BUSY!)/i.exec(formula.slice(index))
      if (error) { index += error[0].length; continue }
    }
    if (formula[index] === '"') {
      index++
      while (index < formula.length) {
        if (formula[index++] !== '"') continue
        if (formula[index] === '"') { index++; continue }
        break
      }
      continue
    }
    const externalName = !identifierCharacter(formula[index - 1]) && readBareFormulaExternalName(formula, index)
    if (externalName) {
      spans.push({ start: externalName.end - externalName.name.length, end: externalName.end, qualifierStart: index,
        identifier: { name: externalName.name, kind: formula[externalName.end] === '[' ? 'table'
          : formula.slice(externalName.end).trimStart()[0] === '(' ? 'function' : 'name',
          sheetName: externalName.qualifier, external: true, threeDimensional: false } })
      index = externalName.end; continue
    }
    // A table token ends immediately before '['. Consume the full specifier
    // before the identifier-boundary guard so captions never become names.
    if (formula[index] === '[' && !readFormulaSheetQualifier(formula, index)) {
      index = readFormulaStructuredSpecifier(formula, index)?.end ?? formula.length
      continue
    }
    if (identifierCharacter(formula[index - 1])) { index++; continue }
    const area = readFormulaReferenceArea(formula, index)
    if (area) { index = area.end; continue }
    const qualifier = readFormulaSheetQualifier(formula, index)
    if (!qualifier && formula[index] === '[') {
      index = readFormulaStructuredSpecifier(formula, index)?.end ?? formula.length
      continue
    }
    const start = qualifier?.end ?? index
    const name = /^[\p{L}_\\][\p{L}\p{M}\p{N}_.\\]*/u.exec(formula.slice(start))?.[0]
    if (!name) { index = qualifier?.end ?? index + 1; continue }
    const end = start + name.length, following = formula.slice(end).trimStart()[0]
    spans.push({ start, end, qualifierStart: index, identifier: { name, kind: following === '(' ? 'function' : following === '[' ? 'table' : 'name',
      ...(qualifier ? { sheetName: qualifier.sheetName } : {}), external: qualifier?.external ?? false, threeDimensional: qualifier?.threeDimensional ?? false } })
    index = end
  }
  return excludeLexicalBindings(formula, spans, calls)
}

export function visitFormulaIdentifiers(formula: string, visit: (identifier: Readonly<FormulaIdentifier>) => void): void {
  if (typeof formula !== 'string') throw new TypeError('公式必须是字符串。')
  for (const span of identifierSpans(formula)) visit({ ...span.identifier })
}

/** Shared by table transforms so a LET/LAMBDA local with the same spelling as
 * a table is not renamed or converted into a workbook reference. */
export function formulaFreeIdentifierPositions(formula: string): ReadonlySet<number> {
  return new Set(identifierSpans(formula).map(span => span.qualifierStart))
}

/** A deleted definition retires the entire qualified token. Keep this option
 * explicit so ordinary identifier transforms still reject malformed names. */
export const DELETED_FORMULA_NAME = Symbol('deleted-formula-name')
export function mapFormulaIdentifiers(formula: string,
  transform: (identifier: Readonly<FormulaIdentifier>) => string | FormulaIdentifierReplacement | typeof DELETED_FORMULA_NAME | undefined): string {
  if (typeof formula !== 'string') throw new TypeError('公式必须是字符串。')
  let result = formula
  for (const span of identifierSpans(formula).reverse()) {
    const replacement = transform({ ...span.identifier })
    if (replacement === undefined || replacement === span.identifier.name) continue
    if (replacement === DELETED_FORMULA_NAME) {
      result = result.slice(0, span.qualifierStart) + '#REF!' + result.slice(span.end)
      continue
    }
    const name = typeof replacement === 'string' ? replacement : replacement.name
    if (!/^[\p{L}_\\][\p{L}\p{M}\p{N}_.\\]*$/u.test(name)) throw new TypeError('变换后的公式标识无效。')
    const qualified = typeof replacement !== 'string'
    if (qualified && (typeof replacement.sheetName !== 'string' || !replacement.sheetName.trim()
      || /[\r\n]/.test(replacement.sheetName))) throw new TypeError('变换后的公式工作表无效。')
    result = result.slice(0, qualified ? span.qualifierStart : span.start)
      + (qualified ? `'${replacement.sheetName.replace(/'/g, "''")}'!` : '') + name + result.slice(span.end)
  }
  return result
}
