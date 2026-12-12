import type { FormulaNode, FormulaRangeReference, FormulaReference } from './formula-types.ts'
import { workbookLinkQualifier } from '../../domain/sheet-external-links.ts'
import { readBareFormulaExternalName, readFormulaReferenceArea, readFormulaSheetQualifier } from './formula-reference-areas.ts'
import { readFormulaStructuredSpecifier } from './formula-structured-references.ts'

export type FormulaTokenKind = 'number' | 'string' | 'reference' | 'range' | 'identifier' | 'structured' | 'operator' | 'leftParen' | 'rightParen' | 'leftBrace' | 'rightBrace' | 'separator' | 'colon' | 'percent' | 'spill' | 'error' | 'eof'
type TokenKind = FormulaTokenKind
interface Token { kind: TokenKind; text: string; reference?: FormulaReference; range?: FormulaRangeReference; sheetName?: string }

export class FormulaSyntaxError extends Error {
  readonly code: string
  readonly position: number
  constructor(code: string, message: string, position: number) {
    super(message)
    this.name = 'FormulaSyntaxError'
    this.code = code
    this.position = position
  }
}

export function parseFormula(formula: string): FormulaNode { return parseExpression(formula, false) }

/** OOXML names can carry an unparenthesized list of absolute areas. */
export function parseFormulaBindingExpression(formula: string): FormulaNode { return parseExpression(formula, true) }

function parseExpression(formula: string, allowAreaList: boolean): FormulaNode {
  if (typeof formula !== 'string' || !formula.trim()) throw new FormulaSyntaxError('FORMULA_EMPTY', 'Formula cannot be empty', 0)
  const source = formula.trim().startsWith('=') ? formula.trim().slice(1) : formula.trim()
  const parser = new Parser(tokenize(source))
  const node = allowAreaList ? parser.parseAreaList() : parser.parseComparison()
  if (parser.peek().kind !== 'eof') throw new FormulaSyntaxError('FORMULA_SYNTAX', `Unexpected token ${parser.peek().text}`, parser.peek().position ?? source.length)
  return node
}

export interface FormulaLexicalToken extends Token { position: number; endPosition: number }
type PositionedToken = FormulaLexicalToken
export interface FormulaNodeSourceSpan { start: number; end: number }
const nodeSourceSpans = new WeakMap<FormulaNode, FormulaNodeSourceSpan>()
export function readFormulaNodeSourceSpan(node: FormulaNode): FormulaNodeSourceSpan | undefined {
  const own = nodeSourceSpans.get(node)
  if (own) return { ...own }
  const children = node.kind === 'binary' ? [node.left, node.right] : node.kind === 'spill' ? [node.operand] : []
  const spans = children.map(readFormulaNodeSourceSpan).filter((span): span is FormulaNodeSourceSpan => span !== undefined)
  return spans.length ? { start: Math.min(...spans.map(span => span.start)), end: Math.max(...spans.map(span => span.end)) } : undefined
}
/** Editor tooling uses the same lexer as calculation, with indices relative to
 * the expression after a leading '=' and inclusive/exclusive token boundaries. */
export function readFormulaLexicalTokens(formula: string): FormulaLexicalToken[] {
  if (typeof formula !== 'string') throw new TypeError('Formula must be a string')
  return tokenize(formula.startsWith('=') ? formula.slice(1) : formula, true).filter(token => token.kind !== 'eof')
}

function tokenize(source: string, allowUnresolvedReference = false): PositionedToken[] {
  const tokens: PositionedToken[] = []
  let index = 0
  const push = (kind: TokenKind, text: string, position: number, extra: Partial<Token> = {}) => tokens.push({ kind, text, position, endPosition: index, ...extra })
  while (index < source.length) {
    const character = source[index]!
    if (/\s/.test(character)) { index += 1; continue }
    const start = index
    const axisSpan = readFormulaReferenceArea(source, start)
    if (axisSpan) {
      const area = axisSpan.area
      if (!allowUnresolvedReference && (area.threeDimensional || area.external && [area.sheetName, area.endSheetName].filter(Boolean).some(name => !workbookLinkQualifier(name)?.sheetName))) throw new FormulaSyntaxError('FORMULA_REFERENCE', 'This workbook has no resolved external or three-dimensional formula source', start)
      if (area.sheetName && area.endSheetName && area.sheetName.toLocaleLowerCase() !== area.endSheetName.toLocaleLowerCase()) {
        throw new FormulaSyntaxError('FORMULA_RANGE', 'A range cannot span different sheets', start)
      }
      const sheetName = area.sheetName ?? area.endSheetName
      const range: FormulaRangeReference = {
        kind: 'range', sheetName,
        start: { kind: 'cell', sheetName, row: area.startRow, column: area.startColumn,
          absoluteRow: area.kind === 'wholeColumn' || area.absoluteStartRow, absoluteColumn: area.kind === 'wholeRow' || area.absoluteStartColumn },
        end: { kind: 'cell', sheetName, row: area.endRow, column: area.endColumn,
          absoluteRow: area.kind === 'wholeColumn' || area.absoluteEndRow, absoluteColumn: area.kind === 'wholeRow' || area.absoluteEndColumn },
      }
      index = axisSpan.end
      if (area.kind === 'cell') push('reference', source.slice(start, index), start, { reference: range.start, sheetName })
      else push('range', source.slice(start, index), start, { range })
      continue
    }
    const qualifier = readFormulaSheetQualifier(source, start)
    if (qualifier) {
      if (!allowUnresolvedReference && (qualifier.threeDimensional || qualifier.external && !workbookLinkQualifier(qualifier.sheetName))) throw new FormulaSyntaxError('FORMULA_REFERENCE', 'Unresolved external or three-dimensional name scope', start)
      index = qualifier.end
      const error = /^#(?:DIV\/0!|N\/A|NAME\?|NULL!|NUM!|REF!|VALUE!|CIRCULAR!|SPILL!|CALC!|GETTING_DATA)/i.exec(source.slice(index))
      if (error) { index += error[0].length; push('error', error[0].toUpperCase(), start); continue }
      const name = /^[\p{L}_\\][\p{L}\p{M}\p{N}_.\\]*/u.exec(source.slice(index))?.[0]
      if (!name) throw new FormulaSyntaxError('FORMULA_NAME', 'Expected a name after sheet qualifier', index)
      index += name.length
      push('identifier', name, start, { sheetName: qualifier.sheetName })
      continue
    }
    if (character === '[') {
      const external = readBareFormulaExternalName(source, start)
      if (external) { index = external.end; push('identifier', external.name, start, { sheetName: external.qualifier }); continue }
      const parsed = readFormulaStructuredSpecifier(source, index)
      if (!parsed) throw new FormulaSyntaxError('FORMULA_REFERENCE', 'Unclosed structured reference', index)
      index = parsed.end; push('structured', parsed.specifier, start); continue
    }
    if (character === '"') {
      index += 1
      let value = ''
      let closed = false
      while (index < source.length) {
        const next = source[index++]!
        if (next === '"') {
          if (source[index] === '"') { value += '"'; index += 1 }
          else { closed = true; break }
        } else value += next
      }
      if (!closed) throw new FormulaSyntaxError('FORMULA_SYNTAX', 'Unclosed string literal', start)
      push('string', value, start)
      continue
    }
    if (character === '#' && ['reference', 'range', 'rightParen', 'rightBrace', 'identifier'].includes(tokens.at(-1)?.kind ?? '')) {
      index += 1; push('spill', character, start); continue
    }
    if (character === '#') {
      const error = /^#(?:DIV\/0!|N\/A|NAME\?|NULL!|NUM!|REF!|VALUE!|CIRCULAR!|SPILL!|CALC!|GETTING_DATA)/i.exec(source.slice(index))
      if (!error) throw new FormulaSyntaxError('FORMULA_SYNTAX', 'Unknown formula error token', start)
      index += error[0].length
      push('error', error[0].toUpperCase(), start)
      continue
    }
    const number = /^(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?/.exec(source.slice(index))
    if (number) {
      const value = Number(number[0])
      if (!Number.isFinite(value)) throw new FormulaSyntaxError('FORMULA_NUMBER', 'Numeric literal is out of range', start)
      index += number[0].length
      push('number', number[0], start)
      continue
    }
    const identifier = /^[\p{L}_\\][\p{L}\p{M}\p{N}_.\\]*/u.exec(source.slice(index))
    if (identifier) {
      index += identifier[0].length
      push('identifier', identifier[0], start)
      continue
    }
    const twoCharacterOperator = source.slice(index, index + 2)
    if (['<=', '>=', '<>', '!='].includes(twoCharacterOperator)) {
      index += 2
      push('operator', twoCharacterOperator === '!=' ? '<>' : twoCharacterOperator, start)
      continue
    }
    if ('+-*/^&=<>@'.includes(character)) { index += 1; push('operator', character, start); continue }
    if (character === '(') { index += 1; push('leftParen', character, start); continue }
    if (character === ')') { index += 1; push('rightParen', character, start); continue }
    if (character === '{') { index += 1; push('leftBrace', character, start); continue }
    if (character === '}') { index += 1; push('rightBrace', character, start); continue }
    if (character === ',' || character === ';') { index += 1; push('separator', character, start); continue }
    if (character === ':') { index += 1; push('colon', character, start); continue }
    if (character === '%') { index += 1; push('percent', character, start); continue }
    throw new FormulaSyntaxError('FORMULA_TOKEN', `Unexpected character ${character}`, start)
  }
  tokens.push({ kind: 'eof', text: '', position: source.length, endPosition: source.length })
  return tokens
}

class Parser {
  private readonly tokens: PositionedToken[]
  private index = 0
  constructor(tokens: PositionedToken[]) { this.tokens = tokens }
  private span<T extends FormulaNode>(node: T, start: number): T {
    nodeSourceSpans.set(node, { start, end: this.tokens[Math.max(0, this.index - 1)]?.endPosition ?? start })
    return node
  }
  peek(): PositionedToken { return this.tokens[this.index] ?? this.tokens.at(-1)! }
  take(): PositionedToken { const token = this.peek(); this.index += 1; return token }
  accept(kind: TokenKind, text?: string): PositionedToken | undefined {
    const token = this.peek()
    if (token.kind !== kind || (text !== undefined && token.text !== text)) return undefined
    this.index += 1
    return token
  }
  expect(kind: TokenKind, text?: string): PositionedToken {
    const token = this.accept(kind, text)
    if (!token) throw new FormulaSyntaxError('FORMULA_SYNTAX', `Expected ${text ?? kind}`, this.peek().position)
    return token
  }
  parseAreaList(): FormulaNode {
    const start = this.peek().position, first = this.parseComparison()
    if (!this.accept('separator', ',')) return first
    // Preserve each area as an independent dependency with its own source span.
    const areas = [first]
    do { areas.push(this.parseComparison()) } while (this.accept('separator', ','))
    return this.span({ kind: 'function', name: 'CUBE', arguments: areas }, start)
  }
  parseComparison(): FormulaNode {
    let node = this.parseConcatenation()
    while (this.peek().kind === 'operator' && ['=', '<>', '<', '>', '<=', '>='].includes(this.peek().text)) {
      const operator = this.take().text
      node = { kind: 'binary', operator, left: node, right: this.parseConcatenation() }
    }
    return node
  }
  private parseConcatenation(): FormulaNode {
    let node = this.parseAddition()
    while (this.accept('operator', '&')) node = { kind: 'binary', operator: '&', left: node, right: this.parseAddition() }
    return node
  }
  private parseAddition(): FormulaNode {
    let node = this.parseMultiplication()
    while (this.peek().kind === 'operator' && ['+', '-'].includes(this.peek().text)) {
      const operator = this.take().text
      node = { kind: 'binary', operator, left: node, right: this.parseMultiplication() }
    }
    return node
  }
  private parseMultiplication(): FormulaNode {
    let node = this.parseUnary()
    while (this.peek().kind === 'operator' && ['*', '/'].includes(this.peek().text)) {
      const operator = this.take().text
      node = { kind: 'binary', operator, left: node, right: this.parseUnary() }
    }
    return node
  }
  private parseUnary(): FormulaNode {
    if (this.peek().kind === 'operator' && ['+', '-', '@'].includes(this.peek().text)) {
      const token = this.take(), operator = token.text as '+' | '-' | '@'
      return this.span({ kind: 'unary', operator, operand: this.parseUnary() }, token.position)
    }
    return this.parsePower()
  }
  private parsePower(): FormulaNode {
    let node = this.parsePostfix()
    if (this.accept('operator', '^')) node = { kind: 'binary', operator: '^', left: node, right: this.parseUnary() }
    return node
  }
  private parsePostfix(): FormulaNode {
    const start = this.peek().position
    let node = this.parsePrimary()
    for (;;) {
      if (this.accept('percent')) node = { kind: 'binary', operator: '/', left: node, right: { kind: 'literal', value: 100 } }
      else if (this.accept('spill')) node = { kind: 'spill', operand: node }
      else if (this.accept('leftParen')) node = { kind: 'invocation', callee: node, arguments: this.parseArguments() }
      else break
    }
    if (this.accept('colon')) {
      const end = this.parsePrimary()
      if (node.kind === 'reference' && end.kind === 'reference') {
        const firstSheet = node.reference.sheetName, lastSheet = end.reference.sheetName
        if (firstSheet && lastSheet && firstSheet.toLocaleLowerCase() !== lastSheet.toLocaleLowerCase()) throw new FormulaSyntaxError('FORMULA_RANGE', 'A range cannot span different sheets', this.peek().position)
        const reference: FormulaRangeReference = { kind: 'range', sheetName: firstSheet ?? lastSheet, start: node.reference, end: end.reference }
        node = { kind: 'range', reference }
      } else if (['reference', 'range', 'function', 'name', 'structured'].includes(node.kind) && ['reference', 'range', 'function', 'name', 'structured'].includes(end.kind)) {
        node = { kind: 'binary', operator: ':', left: node, right: end }
      } else throw new FormulaSyntaxError('FORMULA_RANGE', 'Range endpoints must return references', this.peek().position)
    }
    return this.span(node, start)
  }
  private parsePrimary(): FormulaNode {
    const token = this.take()
    if (token.kind === 'number') return this.span({ kind: 'literal', value: Number(token.text) }, token.position)
    if (token.kind === 'string') return this.span({ kind: 'literal', value: token.text }, token.position)
    if (token.kind === 'error') return this.span({ kind: 'error', code: token.text }, token.position)
    if (token.kind === 'range') {
      if (!token.range) throw new FormulaSyntaxError('FORMULA_REFERENCE', 'Invalid whole-axis reference', token.position)
      return this.span({ kind: 'range', reference: token.range }, token.position)
    }
    if (token.kind === 'structured') return this.span({ kind: 'structured', specifier: token.text }, token.position)
    if (token.kind === 'reference') {
      if (!token.reference) throw new FormulaSyntaxError('FORMULA_REFERENCE', 'Invalid cell reference', token.position)
      return this.span({ kind: 'reference', reference: { ...token.reference, sheetName: token.sheetName } }, token.position)
    }
    if (token.kind === 'leftParen') {
      const node = this.parseAreaList()
      this.expect('rightParen')
      return this.span(node, token.position)
    }
    if (token.kind === 'leftBrace') {
      const rows: FormulaNode[][] = [[]]
      if (this.accept('rightBrace')) throw new FormulaSyntaxError('FORMULA_ARRAY', 'Array constants cannot be empty', token.position)
      for (;;) {
        rows.at(-1)!.push(this.parseComparison())
        if (this.accept('rightBrace')) break
        const separator = this.expect('separator')
        if (separator.text === ';') rows.push([])
      }
      if (rows.some(row => row.length !== rows[0]!.length)) throw new FormulaSyntaxError('FORMULA_ARRAY', 'Array rows must have the same width', token.position)
      return this.span({ kind: 'array', rows }, token.position)
    }
    if (token.kind === 'identifier') {
      if (this.peek().kind === 'structured') return this.span({ kind: 'structured', tableName: token.text, sheetName: token.sheetName, specifier: this.take().text }, token.position)
      if (this.accept('leftParen')) {
        if (token.sheetName) {
          // A qualified callable is a name in its own scope, even when its
          // spelling matches an intrinsic. Bind it like a qualified value.
          const callee: FormulaNode = { kind: 'name', name: token.text, sheetName: token.sheetName }
          nodeSourceSpans.set(callee, { start: token.position, end: token.endPosition })
          return this.span({ kind: 'invocation', callee, arguments: this.parseArguments() }, token.position)
        }
        return this.span({ kind: 'function', name: token.text.replace(/^(?:_(?:xlfn|xlws|xleta)\.)+/i, '').toUpperCase(), arguments: this.parseArguments() }, token.position)
      }
      const upper = token.text.toLocaleUpperCase()
      if (!token.sheetName && upper === 'TRUE') return this.span({ kind: 'literal', value: true }, token.position)
      if (!token.sheetName && upper === 'FALSE') return this.span({ kind: 'literal', value: false }, token.position)
      return this.span({ kind: 'name', name: token.text, sheetName: token.sheetName }, token.position)
    }
    throw new FormulaSyntaxError('FORMULA_SYNTAX', `Unexpected token ${token.text || 'end of formula'}`, token.position)
  }
  private parseArguments(): FormulaNode[] {
    const args: FormulaNode[] = []
    if (this.accept('rightParen')) return args
    for (;;) {
      if (this.peek().kind === 'separator' || this.peek().kind === 'rightParen') args.push({ kind: 'literal', value: null })
      else args.push(this.parseComparison())
      if (this.accept('rightParen')) return args
      this.expect('separator')
    }
  }
}

