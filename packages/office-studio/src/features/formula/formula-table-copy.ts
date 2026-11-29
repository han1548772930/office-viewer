import { mapFormulaTableReferences } from './formula-table-rename.ts'

export interface FormulaTableCopyContext {
  /** Resolve a bare table name in the original formula owner's scope. Explicit
   * structured references remain table references even when a name is shadowed. */
  bareNameIsTable?: (tableName: string, sheetName?: string) => boolean
  /** Original sheet names to copied sheet names. Only matched table tokens are
   * rebound here; A1 references belong to the caller's coordinate transform. */
  sheetNames?: ReadonlyMap<string, string>
}

const quoteSheet = (name: string): string => `'${name.replace(/'/g, "''")}'!`

/** Copy every table binding from the original expression exactly once. The
 * shared lexer retains strings, field captions, functions and foreign books.
 * Opaque slots keep a destination that is also a source name from being copied
 * a second time (including swaps and cycles). */
export function remapCopiedFormulaTableReferences(formula: string, names: ReadonlyMap<string, string>,
  context: FormulaTableCopyContext = {}): string {
  if (!names.size) return formula
  const tables = new Map([...names].map(([source, target]) => [source.toLowerCase(), { source, target }]))
  const sheets = new Map([...(context.sheetNames ?? [])].map(([source, target]) => [source.toLowerCase(), target]))
  // This marker contains no identifier characters and has no overlapping
  // prefix/suffix. It cannot be mistaken for another table token or collide
  // with authored source text, even when that text contains control codes.
  let marker = '\u0000\u0001'
  while (formula.includes(marker)) marker += '\u0001'
  const replacements: string[] = []
  let result = formula
  for (const { source, target } of tables.values()) {
    result = mapFormulaTableReferences(result, source, token => {
      const sheet = token.sheetName === undefined ? undefined : sheets.get(token.sheetName.toLowerCase())
      const qualifier = sheet === undefined ? token.qualifier : quoteSheet(sheet)
      const replacement = qualifier + target + token.suffix
      if (replacement === token.source) return token.source
      const index = replacements.push(replacement) - 1
      return `${marker}${index}${marker}`
    }, sheetName => context.bareNameIsTable?.(source, sheetName) ?? true)
  }
  if (!replacements.length) return formula
  return result.split(marker).map((part, index) => index % 2 ? replacements[Number(part)]! : part).join('')
}
