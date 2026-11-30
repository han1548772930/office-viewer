import { parseFormula, readFormulaLexicalTokens, readFormulaNodeSourceSpan, type FormulaLexicalToken } from './formula-parser.ts'
import { mapFormulaReferenceAreas, translateFormulaReferenceAreas } from './formula-reference-areas.ts'
import type { FormulaNode } from './formula-types.ts'
import { sequenceNodeType, type IExprTreeNode, type ISequenceNode, type SequenceNodeType } from '../../api/formula-public-contract.ts'

function tokenType(token: FormulaLexicalToken, next?: FormulaLexicalToken): SequenceNodeType | undefined {
  if (token.kind === 'number') return sequenceNodeType.NUMBER
  if (token.kind === 'string') return sequenceNodeType.STRING
  if (token.kind === 'reference' || token.kind === 'range') return sequenceNodeType.REFERENCE
  if (token.kind === 'structured' || token.kind === 'identifier' && next?.kind === 'structured') return sequenceNodeType.TABLE
  if (token.kind === 'identifier') return next?.kind === 'leftParen' ? sequenceNodeType.FUNCTION : sequenceNodeType.DEFINED_NAME
  return undefined
}
const children = (node: FormulaNode): FormulaNode[] => node.kind === 'function' ? node.arguments : node.kind === 'binary' ? [node.left, node.right]
  : node.kind === 'unary' || node.kind === 'spill' ? [node.operand] : node.kind === 'array' ? node.rows.flat()
    : node.kind === 'invocation' ? [node.callee, ...node.arguments] : []
function nodeType(node: FormulaNode): SequenceNodeType | undefined {
  return node.kind === 'literal' ? typeof node.value === 'number' ? sequenceNodeType.NUMBER : typeof node.value === 'string' ? sequenceNodeType.STRING : sequenceNodeType.NORMAL
    : node.kind === 'reference' || node.kind === 'range' ? sequenceNodeType.REFERENCE : node.kind === 'function' ? sequenceNodeType.FUNCTION
      : node.kind === 'name' ? sequenceNodeType.DEFINED_NAME : node.kind === 'structured' ? sequenceNodeType.TABLE : node.kind === 'array' ? sequenceNodeType.ARRAY : undefined
}

/** Public editor analysis delegates to the calculation lexer and reference
 * translator. No independent parser or workbook formula scan is introduced. */
export class FormulaLexerTreeBuilder {
  treeBuilder(formula: string): FormulaNode | null { try { return parseFormula(formula) } catch { return null } }
  moveFormulaRefOffset(formula: string, refOffsetX: number, refOffsetY: number, ignoreAbsolute = false): string {
    if (!ignoreAbsolute) return translateFormulaReferenceAreas(formula, refOffsetY, refOffsetX)
    if (!Number.isSafeInteger(refOffsetX) || !Number.isSafeInteger(refOffsetY)) throw new TypeError('公式复制偏移无效。')
    return mapFormulaReferenceAreas(formula, area => {
      const next = { ...area, startRow: area.startRow + (area.kind === 'wholeColumn' ? 0 : refOffsetY),
        endRow: area.endRow + (area.kind === 'wholeColumn' ? 0 : refOffsetY), startColumn: area.startColumn + (area.kind === 'wholeRow' ? 0 : refOffsetX),
        endColumn: area.endColumn + (area.kind === 'wholeRow' ? 0 : refOffsetX) }
      return next.startRow < 0 || next.endRow < 0 || next.startColumn < 0 || next.endColumn < 0 || next.startRow >= 1_048_576
        || next.endRow >= 1_048_576 || next.startColumn >= 16_384 || next.endColumn >= 16_384 ? null : next
    })
  }
  sequenceNodesBuilder(formula: string): Array<string | ISequenceNode> {
    let tokens: FormulaLexicalToken[]
    try { tokens = readFormulaLexicalTokens(formula) } catch { return [] }
    const source = formula.startsWith('=') ? formula.slice(1) : formula, result: Array<string | ISequenceNode> = []
    for (let index = 0; index < tokens.length; index++) {
      const token = tokens[index]!
      let type = tokenType(token, tokens[index + 1]), end = token.endPosition
      if (token.kind === 'leftBrace') {
        let depth = 1, cursor = index + 1
        for (; cursor < tokens.length && depth; cursor++) { if (tokens[cursor]!.kind === 'leftBrace') depth++; if (tokens[cursor]!.kind === 'rightBrace') depth-- }
        if (depth) return []
        end = tokens[cursor - 1]!.endPosition; index = cursor - 1; type = sequenceNodeType.ARRAY
      } else if (type === sequenceNodeType.TABLE && token.kind === 'identifier') { end = tokens[++index]!.endPosition }
      if (type === undefined) { for (const character of source.slice(token.position, end)) result.push(character); continue }
      const text = token.kind === 'string' ? `"${token.text}"` : source.slice(token.position, end)
      result.push({ nodeType: type, token: text, startIndex: token.position, endIndex: Math.max(token.position, end - 1) })
    }
    return result
  }
  getFormulaExprTree(formula: string, _unitId?: string): IExprTreeNode | null {
    let node: FormulaNode
    try { node = parseFormula(formula) } catch { return null }
    const trimmed = formula.trim(), source = trimmed.startsWith('=') ? trimmed.slice(1) : trimmed
    const convert = (node: FormulaNode): IExprTreeNode => {
      const span = readFormulaNodeSourceSpan(node), type = nodeType(node)
      const value = span ? source.slice(span.start, span.end) : node.kind === 'literal' ? node.value === null ? '' : String(node.value) : ''
      return { value, startIndex: span?.start ?? 0, children: children(node).map(convert), ...(type === undefined ? {} : { type }) }
    }
    return convert(node)
  }
}
