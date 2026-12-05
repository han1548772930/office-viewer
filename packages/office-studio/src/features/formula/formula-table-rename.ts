import { readFormulaSheetQualifier } from './formula-reference-areas.ts'
import { readFormulaStructuredSpecifier } from './formula-structured-references.ts'
import { formulaFreeIdentifierPositions } from './formula-identifiers.ts'

export interface FormulaTableReferenceToken {
  source: string
  qualifier: string
  sheetName?: string
  tableName?: string
  specifier?: string
  /** Original whitespace and field syntax following an explicit table name. */
  suffix: string
}

/** One lexical boundary for table rename/removal/conversion. It never enters
 * strings, field captions, functions or external workbook reference tokens. */
export function mapFormulaTableReferences(formula: string, oldName: string,
  transform: (token: FormulaTableReferenceToken) => string,
  bareNameIsTable: (sheetName?: string) => boolean = () => true, implicit = false): string {
  const target = oldName.toLowerCase()
  const free = formulaFreeIdentifierPositions(formula)
  let result = '', cursor = 0, index = 0
  while (index < formula.length) {
    if (formula[index] === '"') {
      index++
      while (index < formula.length) {
        if (formula[index++] !== '"') continue
        if (formula[index] === '"') { index++; continue }
        break
      }
      continue
    }
    const qualifier = readFormulaSheetQualifier(formula, index), start = qualifier?.end ?? index
    const identifier = /^[\p{L}_\\][\p{L}\p{M}\p{N}_.\\]*/u.exec(formula.slice(start))?.[0]
    const end = start + (identifier?.length ?? 0)
    const following = end + (/^\s*/.exec(formula.slice(end))?.[0].length ?? 0)
    const parsed = readFormulaStructuredSpecifier(formula, identifier ? following : start)
    const external = qualifier?.external || qualifier?.threeDimensional
      || /[\]!]/.test(formula.slice(0, index).trimEnd().at(-1) ?? '')
    const tokenBoundary = index === 0 || !/[\p{L}\p{M}\p{N}_.$\\]/u.test(formula[index - 1]!)
    const externalPrefix = !identifier && parsed && (/^\s*!/.test(formula.slice(parsed.end))
      || /^\s*[\p{L}_\\][\p{L}\p{M}\p{N}_.\\]*\s*\[/u.test(formula.slice(parsed.end)))
    const matches = identifier ? identifier.toLowerCase() === target && free.has(index)
      && (parsed || formula[following] !== '(' && bareNameIsTable(qualifier?.sheetName)) : implicit && parsed
    if (matches && !external && !externalPrefix && tokenBoundary) {
      const tokenEnd = parsed?.end ?? end
      result += formula.slice(cursor, index) + transform({ source: formula.slice(index, tokenEnd), qualifier: formula.slice(index, start),
        sheetName: qualifier?.sheetName, tableName: identifier, specifier: parsed?.specifier, suffix: identifier ? formula.slice(end, tokenEnd) : '' })
      cursor = tokenEnd
    }
    // One whole specifier also skips escaped/nested field names and external
    // workbook prefixes; a following table token sees the closing bracket.
    if (parsed) { index = parsed.end; continue }
    if (identifier) { index = end; continue }
    if (qualifier) { index = qualifier.end; continue }
    if (formula[index] === "'") {
      index++
      while (index < formula.length) {
        if (formula[index++] !== "'") continue
        if (formula[index] === "'") { index++; continue }
        break
      }
    } else index++
  }
  return result + formula.slice(cursor)
}

/** Rename local table tokens, retaining authored whitespace and expressions.
 * The caller resolves bare-name shadowing in the real formula owner scope. */
export function renameFormulaTableReferences(formula: string, oldName: string, newName: string | undefined,
  bareNameIsTable: (sheetName?: string) => boolean = () => true, implicit = false): string {
  if (oldName === newName) return formula
  return mapFormulaTableReferences(formula, oldName, token => newName === undefined ? '#REF!'
    : token.qualifier + newName + token.suffix, bareNameIsTable, newName === undefined && implicit)
}
