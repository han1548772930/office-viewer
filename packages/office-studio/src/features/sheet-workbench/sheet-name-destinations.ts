import type { CellRange, SpreadsheetSheet } from '../../domain/model.ts'
import { formulaDefinedNameIdentity, readFormulaDefinedNames, type FormulaDefinedName } from '../formula/formula-defined-names.ts'
import { parseFormula } from '../formula/formula-parser.ts'

interface NameWorkbook {
  activeSheetId?: string
  metadata?: Record<string, unknown>
  sheets: ReadonlyArray<Pick<SpreadsheetSheet, 'id' | 'name' | 'rowCount' | 'columnCount' | 'metadata'>>
}

export interface SheetNameDestination {
  key: string
  id?: string
  name: string
  scope?: string
  expression: string
  sheetId: string
  sheetName: string
  range: CellRange
}

type Location = Pick<SheetNameDestination, 'sheetId' | 'sheetName' | 'range'>

/** A local declaration shadows the workbook declaration even when inaccessible,
 * cyclic or broken. IDs from native metadata and typed names are distinct. */
export function sheetNameDestinations(book: NameWorkbook, active = book.activeSheetId,
  allowed: (sheetId: string, range?: CellRange) => boolean = () => true) {
  const names = readFormulaDefinedNames({ metadata: book.metadata, sheets: book.sheets, activeSheetId: active })
  const sheets = new Map(book.sheets.map(sheet => [sheet.id, sheet]))
  const ids = new Map(book.sheets.map(sheet => [sheet.name.toLowerCase(), sheet.id]))
  const byScope = new Map<string, FormulaDefinedName | null>(), byId = new Map<string, FormulaDefinedName | null>()
  const memo = new Map<string, Location | undefined>()
  for (const name of names) {
    const id = name.record.id
    if (typeof id === 'string' && id) byId.set(id, byId.has(id) ? null : name)
    byScope.set(name.identity, byScope.has(name.identity) ? null : name)
  }
  function named(text: string, sheet?: string) {
    const local = formulaDefinedNameIdentity(sheet, text)
    return byScope.has(local) ? byScope.get(local) : byScope.get(formulaDefinedNameIdentity(undefined, text))
  }
  function locate(first: FormulaDefinedName) {
    const chain: string[] = []
    let entry: FormulaDefinedName | null | undefined = first
    let location: Location | undefined
    while (entry?.expression) {
      if (memo.has(entry.identity)) { location = memo.get(entry.identity); break }
      memo.set(entry.identity, undefined)
      chain.push(entry.identity)
      if (byScope.get(entry.identity) !== entry || entry.owner && (!sheets.has(entry.owner) || !allowed(entry.owner))) break
      let node: ReturnType<typeof parseFormula>
      try { node = parseFormula(entry.expression) } catch { break }
      if (node.kind === 'name') {
        const scope: string | undefined = node.sheetName ? ids.get(node.sheetName.toLowerCase()) : entry.defaultOwner
        if (!scope || !sheets.has(scope) || !allowed(scope)) break
        entry = named(node.name, scope)
        continue
      }
      if (node.kind !== 'reference' && node.kind !== 'range') break
      const qualifier = node.reference.sheetName
      const id = qualifier ? ids.get(qualifier.toLowerCase()) : entry.defaultOwner
      const sheet = id && sheets.get(id)
      if (!sheet) break
      const a = node.kind === 'reference' ? node.reference : node.reference.start
      const b = node.kind === 'reference' ? node.reference : node.reference.end
      const range = { startRow: Math.min(a.row, b.row), endRow: Math.max(a.row, b.row),
        startCol: Math.min(a.column, b.column), endCol: Math.max(a.column, b.column) }
      if (range.startRow < 0 || range.startCol < 0 || range.endRow >= (sheet.rowCount ?? 1_048_576)
        || range.endCol >= (sheet.columnCount ?? 16_384) || !allowed(sheet.id, range)) break
      location = { sheetId: sheet.id, sheetName: sheet.name, range }
      break
    }
    for (const identity of chain) memo.set(identity, location)
    return location
  }
  function visible(entry: FormulaDefinedName) {
    return ![true, 1, '1', 'true'].includes(entry.record.hidden as string | number | boolean)
      && !entry.name.toLowerCase().startsWith('_xlnm.')
  }
  function resolve(entry: FormulaDefinedName | null | undefined): SheetNameDestination | undefined {
    if (!entry?.expression) return
    const location = locate(entry)
    if (!location) return
    const id = typeof entry.record.id === 'string' ? entry.record.id : undefined
    if (id && byId.get(id) !== entry) return
    const key = JSON.stringify([entry.identity, id, entry.expression, location.sheetId, location.range])
    return { key, id, name: entry.name, scope: entry.owner, expression: entry.expression, ...location }
  }
  return {
    hyperlink: (id: string, sheet?: string) => resolve(byId.has(id) ? byId.get(id) : named(id, sheet)),
    byIdentity: (key: string) => {
      let identity: unknown
      try { [identity] = JSON.parse(key) } catch { return undefined }
      if (typeof identity !== 'string') return
      const entry = byScope.get(identity)
      if (!entry || !visible(entry)) return
      const current = resolve(entry)
      if (current?.key === key) return current
    },
    typed: (text: string) => {
      const entry = named(text.trim(), active)
      if (entry && visible(entry)) return resolve(entry)
    },
    list: () => names.flatMap(entry => {
      if (!visible(entry)) return []
      const target = resolve(entry)
      return target ? [target] : []
    }),
  }
}
