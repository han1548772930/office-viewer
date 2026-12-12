import type { CellRange, WorkbookModel } from '../../domain/model.ts'
import { indexFormulaDefinedNames, readFormulaDefinedNames, resolveFormulaDefinedName, type FormulaDefinedName } from '../formula/formula-defined-names.ts'
import { FORMULA_FUNCTION_REGISTRATIONS } from '../formula/formula-function-registry.ts'
import { DELETED_FORMULA_NAME, mapFormulaIdentifiers, visitFormulaIdentifiers } from '../formula/formula-identifiers.ts'
import { columnLabel, formatFormulaSheetQualifier } from '../formula/formula-reference-areas.ts'
import { parseFormula } from '../formula/formula-parser.ts'
import { parseSheetNameAreas } from './sheet-name-destinations.ts'

export const SHEET_DEFINED_NAME_COMMANDS = {
  insert: 'sheet.command.insert-defined-name', set: 'sheet.command.set-defined-name',
  remove: 'sheet.command.remove-defined-name', sidebar: 'sidebar.operation.defined-name',
} as const
export const SHEET_NAME_WORKBOOK_SCOPE = 'AllDefaultWorkbook'
export type SheetNameAction = 'insert' | 'set' | 'remove'
export interface SheetDefinedName {
  unitId: string
  id: string
  name: string
  formulaOrRefString: string
  localSheetId?: string
  hidden?: boolean
  comment?: string
}
export interface SheetNameAccess {
  editSheet(id: string): void
  editCell(id: string, range: CellRange): void
  view(id: string, range?: CellRange): void
  customFunctions?: readonly { name: string }[]
}
const builtins = new Set(FORMULA_FUNCTION_REGISTRATIONS.map(item => item.name.toUpperCase()))
const internal = (name: string) => /^(?:_xlnm\.|_OfficeStudio_)/i.test(name)
const idOf = (entry: FormulaDefinedName) => typeof entry.record.id === 'string' && entry.record.id
  ? entry.record.id : `native:${JSON.stringify([entry.owner, entry.name])}`

export function absoluteSheetNameReference(sheetName: string, ranges: readonly CellRange[]): string {
  const point = (row: number, col: number) => {
    if (!Number.isSafeInteger(row) || !Number.isSafeInteger(col) || row < 0 || col < 0 || row >= 1048576 || col >= 16384) throw new RangeError('定义名称区域超出范围。')
    return `$${columnLabel(col)}$${row + 1}`
  }
  return ranges.map(area => {
    const a = point(area.startRow, area.startCol), b = point(area.endRow, area.endCol)
    return formatFormulaSheetQualifier(sheetName) + (a === b ? a : `${a}:${b}`)
  }).join(',')
}

function nameReferenceValidator(book: WorkbookModel, view: SheetNameAccess['view'], entries = readFormulaDefinedNames(book)) {
  const sheets = new Map(book.sheets.map(sheet => [sheet.name.toLowerCase(), sheet]))
  const sheetIds = new Map(book.sheets.map(sheet => [sheet.id, sheet]))
  const names = new Map<string, FormulaDefinedName>(), ambiguous = new Set<string>()
  for (const entry of entries) {
    if (names.has(entry.identity)) ambiguous.add(entry.identity)
    names.set(entry.identity, entry)
  }
  // Cache only successful checks for this one synchronous permission snapshot.
  const checked = new Set<string>()
  return (expression: string, owner: string) => {
    const pending = [{ expression, owner }], visited = new Set<string>()
    while (pending.length) {
      const current = pending.pop()!
      const base = sheetIds.get(current.owner)
      if (!base) throw new RangeError('定义名称的作用域不存在。')
      const nodes = parseSheetNameAreas(current.expression)
      if (nodes.length > 1 && nodes.some(node => node.kind !== 'reference' && node.kind !== 'range')) throw new TypeError('多区域名称只能包含单元格或区域引用。')
      visitFormulaIdentifiers(current.expression, token => {
        if (token.external || token.threeDimensional || token.kind === 'table') return
        const source = token.sheetName ? sheets.get(token.sheetName.toLowerCase()) : base
        if (!source) throw new RangeError('找不到被引用的工作表。')
        const dependency = resolveFormulaDefinedName(names, token.name, source.id)
        if (!dependency || checked.has(dependency.identity) || visited.has(dependency.identity)) return
        if (ambiguous.has(dependency.identity) || !dependency.expression) throw new Error('引用的定义名称不唯一或缺少表达式。')
        if (dependency.owner) view(dependency.owner)
        visited.add(dependency.identity)
        pending.push({ expression: dependency.expression, owner: dependency.defaultOwner })
      })
      while (nodes.length) {
        const node = nodes.pop()!
        if (node.kind === 'binary') nodes.push(node.left, node.right)
        else if (node.kind === 'unary' || node.kind === 'spill') nodes.push(node.operand)
        else if (node.kind === 'function' || node.kind === 'invocation') {
          if (node.kind === 'invocation') nodes.push(node.callee)
          nodes.push(...node.arguments)
        } else if (node.kind === 'array') for (const row of node.rows) nodes.push(...row)
        else if (node.kind === 'reference' || node.kind === 'range') {
          const sheet = node.reference.sheetName ? sheets.get(node.reference.sheetName.toLowerCase()) : base
          const a = node.kind === 'range' ? node.reference.start : node.reference
          const b = node.kind === 'range' ? node.reference.end : node.reference
          const range = { startRow: Math.min(a.row, b.row), endRow: Math.max(a.row, b.row),
            startCol: Math.min(a.column, b.column), endCol: Math.max(a.column, b.column) }
          if (!sheet || range.startRow < 0 || range.startCol < 0 || range.endRow >= (sheet.rowCount ?? 1048576)
            || range.endCol >= (sheet.columnCount ?? 16384)) throw new RangeError('定义名称引用的工作表或区域无效。')
          view(sheet.id, range)
        } else if ((node.kind === 'name' || node.kind === 'structured') && node.sheetName) {
          const sheet = sheets.get(node.sheetName.toLowerCase())
          if (!sheet) throw new RangeError('找不到定义名称引用的工作表。')
          view(sheet.id)
        }
      }
    }
    for (const identity of visited) checked.add(identity)
  }
}

export function listSheetDefinedNames(book: WorkbookModel, unitId: string, view: SheetNameAccess['view']): SheetDefinedName[] {
  const entries = readFormulaDefinedNames(book), ids = new Set<string>(), identities = new Set<string>()
  const repeatedIds = new Set<string>(), repeatedScopes = new Set<string>()
  const check = nameReferenceValidator(book, view, entries)
  for (const entry of entries) {
    const id = idOf(entry)
    if (ids.has(id)) repeatedIds.add(id)
    if (identities.has(entry.identity)) repeatedScopes.add(entry.identity)
    ids.add(id); identities.add(entry.identity)
  }
  return entries.flatMap(entry => {
    const id = idOf(entry)
    if (internal(entry.name) || !entry.expression || repeatedIds.has(id) || repeatedScopes.has(entry.identity)) return []
    try {
      if (entry.owner) view(entry.owner)
      check(entry.expression, entry.defaultOwner)
    } catch { return [] }
    return [{ unitId, id, name: entry.name, formulaOrRefString: entry.expression,
      localSheetId: entry.owner ?? SHEET_NAME_WORKBOOK_SCOPE, hidden: [true, 1, '1', 'true'].includes(entry.record.hidden as boolean),
      ...(typeof entry.record.comment === 'string' ? { comment: entry.record.comment } : {}) }]
  })
}

export function validateSheetDefinedName(book: WorkbookModel, input: SheetDefinedName, access: SheetNameAccess, existingId?: string) {
  const { name, id, localSheetId, formulaOrRefString, hidden, comment } = input
  if (typeof id !== 'string' || !id.trim() || typeof name !== 'string' || name.length > 255 || internal(name)
    || !/^[\p{L}_\\][\p{L}\p{M}\p{N}_.\\]*$/u.test(name) || /^(?:R\d*C\d*|R|C)$/i.test(name)
    || parseFormula(name).kind !== 'name') throw new TypeError('请输入有效的名称，不能使用单元格地址或保留名称。')
  const lower = name.toLowerCase()
  if (readFormulaDefinedNames(book).some(entry => idOf(entry) !== existingId && (idOf(entry) === id || entry.name.toLowerCase() === lower))
    || book.sheets.some(sheet => sheet.name.toLowerCase() === lower) || book.tables?.some(table => table.name.toLowerCase() === lower)
    || builtins.has(name.toUpperCase()) || access.customFunctions?.some(item => item.name.toLowerCase() === lower)) throw new Error('定义名称与已有名称、工作表、表格或函数冲突。')
  if (hidden !== undefined && typeof hidden !== 'boolean' || comment !== undefined && typeof comment !== 'string'
    || typeof formulaOrRefString !== 'string' || !formulaOrRefString.trim() || /^\s*==/.test(formulaOrRefString)) throw new TypeError('定义名称参数无效。')
  const owner = localSheetId === SHEET_NAME_WORKBOOK_SCOPE ? undefined : localSheetId
  if (owner !== undefined && !book.sheets.some(sheet => sheet.id === owner)) throw new RangeError('工作表作用域无效。')
  if (owner) access.editSheet(owner)
  nameReferenceValidator(book, access.view)(formulaOrRefString, owner ?? book.activeSheetId)
}

function rewriteReferences(book: WorkbookModel, old: FormulaDefinedName, next: SheetDefinedName | undefined, access: SheetNameAccess) {
  const names = indexFormulaDefinedNames(book), ids = new Map(book.sheets.map(sheet => [sheet.name.toLowerCase(), sheet.id]))
  const owner = next?.localSheetId === SHEET_NAME_WORKBOOK_SCOPE ? undefined : next?.localSheetId
  if (next && next.name === old.name && owner === old.owner) return
  const scope = book.sheets.find(sheet => sheet.id === owner)
  function rewrite(value: string, sheetId: string) {
    return mapFormulaIdentifiers(value, token => {
      if (token.external || token.threeDimensional || token.kind === 'table' || token.name.toLowerCase() !== old.name.toLowerCase()) return
      const id = token.sheetName ? ids.get(token.sheetName.toLowerCase()) : sheetId
      if (!id || resolveFormulaDefinedName(names, token.name, id)?.identity !== old.identity) return
      if (!next) return DELETED_FORMULA_NAME
      if (scope && scope.id !== id) return { name: next.name, sheetName: scope.name }
      return next.name
    })
  }
  for (const sheet of book.sheets) for (const cell of Object.values(sheet.cells)) {
    if (!cell.formula) continue
    const formula = rewrite(cell.formula, sheet.id)
    if (formula === cell.formula) continue
    access.editSheet(sheet.id)
    access.editCell(sheet.id, { startRow: cell.row, endRow: cell.row, startCol: cell.col, endCol: cell.col })
    cell.formula = formula
  }
  for (const entry of names.values()) {
    if (!entry.expression || entry.identity === old.identity) continue
    const expression = rewrite(entry.expression, entry.defaultOwner)
    if (expression === entry.expression) continue
    if (entry.owner) access.editSheet(entry.owner)
    if (entry.record.refersTo !== undefined) entry.record.refersTo = expression
    if (entry.record.formulaOrRefString !== undefined) entry.record.formulaOrRefString = expression
  }
}

/** The caller owns a detached candidate. Retire the exact metadata record so
 * imported local names never leave a second declaration behind. */
export function applySheetDefinedName(book: WorkbookModel, action: SheetNameAction, input: SheetDefinedName, access: SheetNameAccess) {
  if (book.id && book.id !== input.unitId) throw new Error('定义名称不属于当前工作簿。')
  const entries = readFormulaDefinedNames(book), matches = entries.filter(entry => idOf(entry) === input.id)
  const old = matches[0]
  if (action === 'insert') {
    if (matches.length || entries.length >= 8192) throw new Error('定义名称标识重复或已达上限。')
  } else {
    if (!old || matches.length !== 1 || internal(old.name) || entries.filter(item => item.identity === old.identity).length !== 1
      || !old.expression || action === 'remove' && input.name !== old.name) throw new Error('找不到唯一的原定义名称。')
    if (old.owner) access.editSheet(old.owner)
    nameReferenceValidator(book, access.view, entries)(old.expression, old.defaultOwner)
  }
  if (action !== 'remove') validateSheetDefinedName(book, input, access, old && idOf(old))
  if (old) {
    rewriteReferences(book, old, action === 'remove' ? undefined : input, access)
    for (const container of [book, ...book.sheets]) {
      const values = container.metadata?.[old.key]
      if (Array.isArray(values) && values.includes(old.record)) values.splice(values.indexOf(old.record), 1)
    }
  }
  if (action === 'remove') return
  const record: Record<string, unknown> = { ...old?.record, id: input.id, name: input.name, hidden: input.hidden ?? false,
    localSheetId: input.localSheetId ?? SHEET_NAME_WORKBOOK_SCOPE, formulaOrRefString: input.formulaOrRefString, refersTo: input.formulaOrRefString }
  for (const key of ['sheet', 'sheetId', 'subUnitId', 'comment']) delete record[key]
  if (input.comment !== undefined) record.comment = input.comment
  const metadata = book.metadata ??= {}
  const names = metadata.definedNames ??= []
  if (!Array.isArray(names)) throw new TypeError('工作簿定义名称数据无效。')
  names.push(record)
}
