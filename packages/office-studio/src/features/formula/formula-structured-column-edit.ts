import { readFormulaSheetQualifier } from './formula-reference-areas.ts'
import { readFormulaStructuredParts, readFormulaStructuredSpecifier } from './formula-structured-references.ts'

/** Delete only references to removed columns, preserving strings, other tables,
 * escaped column names and external workbooks. Implicit [@Column] is resolved
 * by the caller's actual owning table, never the active worksheet selection. */
export function invalidateFormulaTableColumns(formula: string, tableName: string, removedColumns: ReadonlySet<string>, implicit = false): string {
  if (!removedColumns.size) return formula
  let result = '', cursor = 0, index = 0
  const target = tableName.toLowerCase()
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
    const nameEnd = start + (identifier?.length ?? 0)
    const bracket = identifier ? nameEnd + (/^\s*/.exec(formula.slice(nameEnd))?.[0].length ?? 0) : start
    const parsed = readFormulaStructuredSpecifier(formula, bracket)
    if (parsed) {
      const external = qualifier?.external || qualifier?.threeDimensional || /[\]!]/.test(formula.slice(0, index).trimEnd().at(-1) ?? '')
      const matchesTable = identifier ? identifier.toLowerCase() === target : implicit
      const parts = readFormulaStructuredParts(parsed.specifier)
      // A bracketed external-workbook prefix is followed by a table name.
      const suffix = formula.slice(parsed.end)
      const externalPrefix = !identifier && (/^\s*!/.test(suffix)
        || /^\s*[\p{L}_\\][\p{L}\p{M}\p{N}_.\\]*\s*\[/u.test(suffix))
      if (!external && !externalPrefix && matchesTable && parts?.columns.some(column => removedColumns.has(column.toLowerCase()))) {
        result += formula.slice(cursor, index) + '#REF!'; cursor = parsed.end
      }
      index = parsed.end; continue
    }
    if (identifier) { index = start + identifier.length; continue }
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
