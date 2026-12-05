import type { CellRange, CellScalar, SheetLegacyQueryTable, SpreadsheetSheet, WorkbookModel } from '../../domain/model.ts'
import { readFormulaReferenceArea } from '../formula/formula-reference-areas.ts'
import { sheetRangesEqual, sheetRangesIntersect } from './sheet-range-command.ts'

const MAX_QUERY_CELLS = 65_536
const identity = (name: string): string => name.toLowerCase()
const object = (value: unknown): Record<string, unknown> => value && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : {}
const validName = (name: unknown): name is string => typeof name === 'string' && name.length > 0 && name.length <= 1024
  && name.trim() === name && new TextEncoder().encode(name).byteLength <= 1024 && !/[\u0000-\u001f\u007f-\u009f]/.test(name)

export function normalizeLegacyQueryTables(value: unknown): SheetLegacyQueryTable[] {
  if (!Array.isArray(value) || value.length > 128) return []
  const queries: SheetLegacyQueryTable[] = [], names = new Set<string>()
  for (const item of value) {
    const { name, hasHeaders, policy } = object(item)
    if (!validName(name) || typeof hasHeaders !== 'boolean' || policy !== 'fixedOverwrite' && policy !== 'disabled' && policy !== 'cacheOnly'
      || names.has(identity(name))) return []
    names.add(identity(name)); queries.push({ name, hasHeaders, policy })
  }
  return queries
}

export interface SheetLegacyQueryTarget extends SheetLegacyQueryTable { range?: CellRange }

/** Resolve the current named range, not the untrusted text in the original query. */
function legacyQueryRange(workbook: WorkbookModel, sheet: SpreadsheetSheet, query: SheetLegacyQueryTable): CellRange | undefined {
  const named = (raw: unknown) => Array.isArray(raw) ? raw.map(object).filter(entry => typeof entry.name === 'string' && identity(entry.name) === identity(query.name)) : []
  const own = (value: unknown) => typeof value === 'string' && identity(value) === identity(sheet.name)
  const local = named(workbook.metadata?.localDefinedNames).filter(entry => own(entry.sheet))
  const choices = local.length ? local : named(workbook.metadata?.definedNames)
  const formula = choices[0]?.refersTo
  if (choices.length !== 1 || typeof formula !== 'string') return undefined
  const text = formula.trim().replace(/^=\s*/, ''), match = readFormulaReferenceArea(text, 0), ref = match?.area
  if (!ref || match.end !== text.length || ref.external || ref.threeDimensional || ref.kind !== 'rectangle' && ref.kind !== 'cell'
    || !(ref.sheetName ? own(ref.sheetName) : local.length > 0) || ref.endSheetName && !own(ref.endSheetName)
    || !ref.absoluteStartRow || !ref.absoluteEndRow || !ref.absoluteStartColumn || !ref.absoluteEndColumn) return undefined
  const range = { startRow: Math.min(ref.startRow, ref.endRow) + Number(query.hasHeaders), endRow: Math.max(ref.startRow, ref.endRow),
    startCol: Math.min(ref.startColumn, ref.endColumn), endCol: Math.max(ref.startColumn, ref.endColumn) }
  if (range.startRow > range.endRow || range.endRow >= (sheet.rowCount ?? 1_048_576) || range.endCol >= (sheet.columnCount ?? 16_384)
    || (range.endRow - range.startRow + 1) * (range.endCol - range.startCol + 1) > MAX_QUERY_CELLS) return undefined
  return range
}

export function sheetLegacyQueryTargets(workbook: WorkbookModel, sheet: SpreadsheetSheet): SheetLegacyQueryTarget[] {
  return normalizeLegacyQueryTables(sheet.legacyQueryTables).map(query => ({ ...query, range: legacyQueryRange(workbook, sheet, query) }))
}

export function requireLegacyQueryRefreshTarget(workbook: WorkbookModel, sheet: SpreadsheetSheet, name: string) {
  const targets = sheetLegacyQueryTargets(workbook, sheet)
  const query = targets.find(entry => identity(entry.name) === identity(name)), range = query?.range
  if (!query || query.policy !== 'fixedOverwrite' || !range) throw new Error('此查询没有可安全刷新的固定范围，已保留旧缓存。')
  if (sheet.mergedRanges.some(merge => sheetRangesIntersect(merge, range))
    || targets.some(other => other !== query && other.range && sheetRangesIntersect(other.range, range))
    || workbook.tables?.some(table => table.sheetId === sheet.id && sheetRangesIntersect(table.range, range))
    || workbook.pivotTables?.some(pivot => pivot.anchor.subUnitId === sheet.id && pivot.outputRange && sheetRangesIntersect(pivot.outputRange, range))) {
    throw new Error('查询结果区与合并单元格、其他查询、结构化表或透视输出重叠。')
  }
  return { ...query, range }
}

export function sameLegacyQueryTarget(a: SheetLegacyQueryTarget & { range: CellRange }, b: SheetLegacyQueryTarget & { range: CellRange }): boolean {
  return a.name === b.name && a.policy === b.policy && a.hasHeaders === b.hasHeaders && sheetRangesEqual(a.range, b.range)
}

/** Require provider rows to fit the retained layout; never resize the sheet or execute provider strings as formulas. */
export function prepareLegacyQueryRows(input: unknown, range: CellRange): CellScalar[][] {
  const height = range.endRow - range.startRow + 1, width = range.endCol - range.startCol + 1
  if (!Array.isArray(input) || input.length > height) throw new RangeError('查询结果超出原固定行数。')
  let textUnits = 0
  return Array.from(input, (row: unknown): CellScalar[] => {
    if (!Array.isArray(row) || row.length !== width) throw new RangeError('查询结果列数与原固定范围不一致。')
    return Array.from(row, (value: unknown): CellScalar => {
      if (value === null || typeof value === 'boolean' || typeof value === 'number' && Number.isFinite(value)) return value
      if (typeof value === 'string' && value.length <= 32_767) {
        textUnits += value.length
        if (textUnits <= 8 * 1024 * 1024) return value
      }
      throw new TypeError('查询数据必须是有效的文字、数值、逻辑值或空值，并在容量上限内。')
    })
  })
}
