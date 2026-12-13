import { readFormulaReferenceArea, scanFormulaReferenceAreas } from '../formula/formula-reference-areas.ts'
import { readFormulaStructuredParts, readFormulaStructuredSpecifier } from '../formula/formula-structured-references.ts'

interface Scope {
  kind: 'LET' | 'LAMBDA' | '(' | '{' | 'aggregate'
  start: number
  argument: number
  pending?: string
  names: Set<string>
}

// Accept a new array producer only inside a known scalar reduction. Standalone
// spills need an authorized footprint, which a single rcc snapshot lacks.
const reductions = new Set(['SUM', 'AVERAGE', 'MIN', 'MAX', 'COUNT', 'COUNTA', 'SUMPRODUCT', 'ROWS', 'COLUMNS'])
const arrayInputs = new Set(['FILTER', 'SORT', 'SORTBY', 'UNIQUE', 'SEQUENCE', 'TAKE', 'DROP', 'CHOOSECOLS',
  'CHOOSEROWS', 'HSTACK', 'VSTACK', 'TOCOL', 'TOROW', 'TRANSPOSE', 'WRAPROWS', 'WRAPCOLS', 'EXPAND', 'XLOOKUP',
  'XMATCH', '_XLWS.FILTER', '_XLWS.SORT'])
const calls = new Set(['ABS', 'ROUND', 'LEN', 'IFERROR', 'IFNA',
  'IF', 'AND', 'OR', 'NOT', 'ISERROR', 'ISNA', 'ISNUMBER', 'ISTEXT', 'SUMIF', 'SUMIFS', 'COUNTIF', 'COUNTIFS',
  'AVERAGEIF', 'AVERAGEIFS', 'MAP', 'BYROW', 'BYCOL', 'REDUCE', 'SCAN', 'MAKEARRAY'])

function literalIndirect(body: string, allowRange: boolean): boolean {
  const text = /^\s*"([^"]+)"\s*(?:[,;]\s*TRUE\s*)?\)/i.exec(body)?.[1]
  if (!text || /[\[\]]/.test(text)) return false
  const match = readFormulaReferenceArea(text, 0)
  return !!match && match.end === text.length && !!match.area.sheetName && !match.area.endQualifier
    && !match.area.external && !match.area.threeDimensional && (allowRange || match.area.kind === 'cell')
}

/** Prove that neither side of a historical cut will capture a new worksheet
 * name. This is a lexical guard, not evaluation. Keep it in step with the
 * native revision writer. The stack is shared across A1 spans. */
export function transportableRevisionFormula(formula: string, bound: boolean): boolean {
  const references = scanFormulaReferenceAreas(formula)
  const scopes: Scope[] = [], visible = new Map<string, number>()
  // A split immediately before an address is not a closed error literal.
  const literal = /"(?:[^"]|"")*"|(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?|#(?:DIV\/0!|N\/A|NAME\?|NULL!|NUM!|REF!|VALUE!|SPILL!|CALC!|GETTING_DATA)(?=$|[\s=+*/^%&<>(),;{}-])/iy
  const word = /[\p{L}_\\][\p{L}\p{N}\u0300-\u036f_.\\]*/uy
  const open = (kind: Scope['kind'], start: number) => scopes.push({ kind, start, argument: 0, names: new Set() })
  let cursor = 0, index = 0, reductionsOpen = 0
  while (cursor < formula.length) {
    const span = references[index]
    if (span && cursor > span.start) return false
    if (span?.start === cursor) {
      const { area } = span
      if (!area.sheetName && !bound || area.external || area.threeDimensional
        || area.endSheetName && area.endSheetName.toLowerCase() !== area.sheetName?.toLowerCase()) return false
      cursor = span.end
      index++
      continue
    }
    literal.lastIndex = word.lastIndex = cursor
    if (literal.test(formula)) { cursor = literal.lastIndex; continue }
    const scope = scopes.at(-1)
    const token = word.exec(formula)?.[0]
    if (token) {
      const name = token.toUpperCase(), end = word.lastIndex
      if (formula[end] === '[') {
        const span = readFormulaStructuredSpecifier(formula, end)
        if (!span || reductionsOpen === 0 || visible.has(name) || /[!"]|(^|[^'])@/.test(span.specifier)) return false
        const parts = readFormulaStructuredParts(span.specifier)
        if (!parts || parts.thisRow || !parts.columns.length && !parts.selectors.size
          || parts.columns.length > 2 || parts.columns.length === 2 && !parts.interval) return false
        cursor = span.end
        continue
      }
      let next = end
      while (next < formula.length && /\s/.test(formula[next]!)) next++
      if (formula[next] === '(') {
        const fn = name.replace(/^_XLFN\./, '')
        if (fn === 'LET' || fn === 'LAMBDA') open(fn, next + 1)
        else if (fn === 'INDIRECT' && literalIndirect(formula.slice(next + 1), reductionsOpen > 0)) open('(', next + 1)
        else if (visible.has(name) || calls.has(fn) || reductionsOpen > 0 && arrayInputs.has(fn)) open('(', next + 1)
        else if (reductions.has(fn)) { reductionsOpen++; open('aggregate', next + 1) }
        else return false
        cursor = next + 1
        continue
      }
      if (scope && (scope.kind === 'LAMBDA' || scope.kind === 'LET' && scope.argument % 2 === 0)
        && (formula[next] === ',' || formula[next] === ';') && !formula.slice(scope.start, cursor).trim()) {
        const local = name.replace(/^_XLPM\./, '')
        if (!/^[\p{L}_\\][\p{L}\p{N}\u0300-\u036f_\\]*$/u.test(local) || /^(?:R|C|TRUE|FALSE|LET|LAMBDA|INDIRECT|OFFSET)$/.test(local) || scope.names.has(name)) return false
        scope.pending = name
      } else if (name !== 'TRUE' && name !== 'FALSE' && !visible.has(name)) return false
      cursor = end
      continue
    }
    const ch = formula[cursor++]!
    if (ch === '(' || ch === '{') open(ch, cursor)
    else if (ch === ')' || ch === '}') {
      if (!scope || (scope.kind === '{') !== (ch === '}')) return false
      if (scope.kind === 'LET' && (scope.argument < 2 || scope.argument % 2 !== 0)) return false
      if ((scope.kind === 'LET' || scope.kind === 'LAMBDA') && !formula.slice(scope.start, cursor - 1).trim()) return false
      for (const name of scope.names) {
        const remaining = visible.get(name)! - 1
        if (remaining) visible.set(name, remaining)
        else visible.delete(name)
      }
      if (scope.kind === 'aggregate') reductionsOpen--
      scopes.pop()
    } else if (ch === ',' || ch === ';') {
      if (scope && (scope.kind === 'LET' || scope.kind === 'LAMBDA')) {
        const name = scope.pending
        if (!name || !formula.slice(scope.start, cursor - 1).trim()) return false
        // A LET initializer still sees the outer name, not its own declaration.
        if (scope.kind === 'LAMBDA' || scope.argument % 2 === 1) {
          visible.set(name, (visible.get(name) ?? 0) + 1)
          scope.names.add(name)
          scope.pending = undefined
        }
        scope.argument++
        scope.start = cursor
      }
    } else if (!/[\s=+*/^%&<>-]/.test(ch)) return false
  }
  return !scopes.length && index === references.length
}
