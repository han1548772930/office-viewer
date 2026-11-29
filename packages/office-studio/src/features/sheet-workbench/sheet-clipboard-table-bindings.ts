import type { SheetTableModel, WorkbookModel } from '../../domain/model.ts'
import { indexFormulaDefinedNames, resolveFormulaDefinedName } from '../formula/formula-defined-names.ts'
import type { FormulaTableCopyContext } from '../formula/formula-table-copy.ts'
import type { SheetClipboardSnapshot, SheetClipboardTableFormulaScope } from './sheet-clipboard-types.ts'

/** Record only name resolution, without copying unrelated name expressions. */
export function captureSheetClipboardTableFormulaScope(workbook: WorkbookModel, tables: readonly SheetTableModel[]): SheetClipboardTableFormulaScope | undefined {
  if (!tables.length) return undefined
  const names = indexFormulaDefinedNames(workbook), sheetNames = new Map(workbook.sheets.map(sheet => [sheet.id, sheet.name]))
  return { version: 1, sheetNames: [...sheetNames.values()], tables: tables.map(table => {
    const key = table.name.toLowerCase()
    return { name: table.name, globalShadowed: names.has(`*:${key}`), shadowedSheetNames: [...names.values()]
      .filter(name => name.name.toLowerCase() === key && name.owner !== undefined && sheetNames.has(name.owner))
      .map(name => sheetNames.get(name.owner!)!) }
  }) }
}

export function assertSheetClipboardTableFormulaScope(snapshot: SheetClipboardSnapshot): void {
  const scope = snapshot.source?.tableFormulaScope
  if (scope === undefined) return
  const fail = (): never => { throw new TypeError('剪贴板表格公式的源名称作用域无效。') }
  const object = (value: unknown): value is Record<string, unknown> => value !== null && typeof value === 'object' && !Array.isArray(value)
  if (!object(scope) || scope.version !== 1 || Object.keys(scope).some(key => !['version', 'sheetNames', 'tables'].includes(key))
    || !Array.isArray(scope.sheetNames) || scope.sheetNames.length > 16_384 || !Array.isArray(scope.tables) || scope.tables.length > 24_576) fail()
  const validName = (name: unknown): name is string => typeof name === 'string' && name.length > 0 && name.length <= 255
  if (!scope.sheetNames.every(validName)) fail()
  const sheets = new Set(scope.sheetNames.map(name => name.toLowerCase()))
  if (sheets.size !== scope.sheetNames.length || !sheets.has(snapshot.source!.sheetName.toLowerCase())) fail()
  const copied = new Set((snapshot.workbookResources?.tables ?? []).map(table => table.name.toLowerCase())), seen = new Set<string>()
  let shadows = 0
  for (const table of scope.tables) {
    if (!object(table) || Object.keys(table).some(key => !['name', 'globalShadowed', 'shadowedSheetNames'].includes(key))
      || !validName(table.name) || typeof table.globalShadowed !== 'boolean' || !Array.isArray(table.shadowedSheetNames)
      || !table.shadowedSheetNames.every(validName)) fail()
    const name = table.name.toLowerCase(), local = table.shadowedSheetNames.map(sheet => sheet.toLowerCase())
    shadows += local.length
    if (!copied.has(name) || seen.has(name) || local.some(sheet => !sheets.has(sheet)) || new Set(local).size !== local.length || shadows > 8192) fail()
    seen.add(name)
  }
  if (seen.size !== copied.size) fail()
}

export function sheetClipboardTableCopyContext(snapshot: SheetClipboardSnapshot, original: WorkbookModel, targetSheetName: string): FormulaTableCopyContext {
  const source = snapshot.source, scope = source?.tableFormulaScope
  const bindings = new Map(scope?.tables.map(table => [table.name.toLowerCase(), { global: table.globalShadowed,
    locals: new Set(table.shadowedSheetNames.map(name => name.toLowerCase())) }]) ?? [])
  const sheets = new Set(scope?.sheetNames.map(name => name.toLowerCase()) ?? [])
  const names = source?.unitId === original.id && !scope ? indexFormulaDefinedNames(original) : undefined
  return { sheetNames: new Map(source ? [[source.sheetName, targetSheetName]] : []), bareNameIsTable: (name, qualifiedSheet) => {
    if (scope) {
      const sheet = (qualifiedSheet ?? source!.sheetName).toLowerCase(), binding = bindings.get(name.toLowerCase())
      return binding !== undefined && sheets.has(sheet) && !binding.global && !binding.locals.has(sheet)
    }
    if (!names) throw new TypeError('剪贴板缺少裸表名的源作用域，请重新复制源表格。')
    const owner = qualifiedSheet ? original.sheets.find(sheet => sheet.name.toLowerCase() === qualifiedSheet.toLowerCase())?.id : source?.sheetId
    return owner !== undefined && resolveFormulaDefinedName(names, name, owner) === undefined
  } }
}
