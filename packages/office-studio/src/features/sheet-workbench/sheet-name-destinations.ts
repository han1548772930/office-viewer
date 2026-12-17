import type { CellRange, SpreadsheetSheet } from '../../domain/model.ts'
import { formulaDefinedNameIdentity, readFormulaDefinedNames, type FormulaDefinedName } from '../formula/formula-defined-names.ts'
import { parseFormula, readFormulaLexicalTokens } from '../formula/formula-parser.ts'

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
  ranges: CellRange[]
}

type Location = Pick<SheetNameDestination, 'sheetId' | 'sheetName' | 'range' | 'ranges'> & { areaCount: number }

/** Token positions exclude the leading equals sign. Commas inside quoted sheet
 * names, function calls, structured references and arrays are not area breaks. */
export function parseSheetNameAreas(expression: string) {
  const source = expression.trim().replace(/^=/, '')
  const parts: string[] = []
  let start = 0, depth = 0
  for (const token of readFormulaLexicalTokens(source)) {
    if (token.kind === 'leftParen' || token.kind === 'leftBrace') depth++
    if (token.kind === 'rightParen' || token.kind === 'rightBrace') depth--
    if (depth === 0 && token.kind === 'separator' && token.text === ',') {
      parts.push(source.slice(start, token.position))
      start = token.endPosition
    }
  }
  parts.push(source.slice(start))
  return parts.map(part => parseFormula(part))
}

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
      let nodes: ReturnType<typeof parseSheetNameAreas>
      try { nodes = parseSheetNameAreas(entry.expression) } catch { break }
      const node = nodes[0]
      if (nodes.length === 1 && node?.kind === 'name') {
        const scope: string | undefined = node.sheetName ? ids.get(node.sheetName.toLowerCase()) : entry.defaultOwner
        if (!scope || !sheets.has(scope) || !allowed(scope)) break
        entry = named(node.name, scope)
        continue
      }
      let owner: NameWorkbook['sheets'][number] | undefined
      const ranges: CellRange[] = []
      let areaCount = 0
      for (const area of nodes) {
        if (area.kind !== 'reference' && area.kind !== 'range') break
        const qualifier = area.reference.sheetName
        const id = qualifier ? ids.get(qualifier.toLowerCase()) : entry.defaultOwner
        const sheet = id && sheets.get(id)
        if (!sheet) break
        const a = area.kind === 'reference' ? area.reference : area.reference.start
        const b = area.kind === 'reference' ? area.reference : area.reference.end
        const range = { startRow: Math.min(a.row, b.row), endRow: Math.max(a.row, b.row),
          startCol: Math.min(a.column, b.column), endCol: Math.max(a.column, b.column) }
        if (range.startRow < 0 || range.startCol < 0 || range.endRow >= (sheet.rowCount ?? 1_048_576)
          || range.endCol >= (sheet.columnCount ?? 16_384) || !allowed(sheet.id, range)) break
        // Validate the full union, but only select areas on its first worksheet.
        owner ??= sheet
        if (owner.id === sheet.id) ranges.push(range)
        areaCount++
      }
      if (owner && ranges[0] && areaCount === nodes.length) {
        location = { sheetId: owner.id, sheetName: owner.name, range: ranges[0], ranges, areaCount }
      }
      break
    }
    for (const identity of chain) memo.set(identity, location)
    return location
  }
  function visible(entry: FormulaDefinedName) {
    return ![true, 1, '1', 'true'].includes(entry.record.hidden as string | number | boolean)
      && !entry.name.toLowerCase().startsWith('_xlnm.')
  }
  function resolve(entry: FormulaDefinedName | null | undefined, singleArea = false): SheetNameDestination | undefined {
    if (!entry?.expression) return
    const location = locate(entry)
    if (!location || singleArea && location.areaCount !== 1) return
    const id = typeof entry.record.id === 'string' ? entry.record.id : undefined
    if (id && byId.get(id) !== entry) return
    const key = JSON.stringify([entry.identity, id, entry.expression, location.sheetId, location.ranges])
    const { sheetId, sheetName, range, ranges } = location
    return { key, id, name: entry.name, scope: entry.owner, expression: entry.expression, sheetId, sheetName, range, ranges }
  }
  return {
    hyperlink: (id: string, sheet?: string) => {
      return resolve(byId.has(id) ? byId.get(id) : named(id, sheet), true)
    },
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
