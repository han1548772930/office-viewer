import { formulaArray } from './formula-array-runtime.ts'
import { formulaError, isFormulaError, type FormulaValue } from './formula-types.ts'
import { failFormula, formulaArity, type FormulaFunctionContext, type FormulaFunctionResult } from './formula-function-context.ts'
import { visiblePivotGet } from './formula-visible-pivot.ts'

const columnName = (column: number) => { let result = ''; for (let value = column + 1; value > 0; value = Math.floor((value - 1) / 26)) result = String.fromCharCode(65 + (value - 1) % 26) + result; return result }
function formatCode(pattern: string | undefined): string {
  if (!pattern || /^general$/i.test(pattern.trim())) return 'G'
  const normalized = pattern.split(';')[0]!.replace(/"[^"]*"|\\.|_.|\*./gu, '').toLowerCase(), decimals = normalized.match(/\.([0#?]+)/)?.[1]?.length ?? 0
  return /[yd]/.test(normalized) ? 'D4' : /h|s/.test(normalized) ? /s/.test(normalized) ? 'D8' : 'D9'
    : /%/.test(normalized) ? `P${decimals}` : /e[+-]?0+/.test(normalized) ? `S${decimals}` : /[$£¥€]/.test(normalized) ? `C${decimals}`
      : /,/.test(normalized) ? `,${decimals}` : /[0#?]/.test(normalized) ? `F${decimals}` : 'G'
}
const normalizeField = (name: string) => name.trim().replace(/^(?:sum|count|average|max|min|product|count numbers|stddevp?|varp?) of /i, '').toLowerCase()
export function evaluateInformationFunctions(name: string, context: FormulaFunctionContext): FormulaFunctionResult {
  if (name === 'CELL') {
    formulaArity(context, 2)
    const reference = context.reference(1)
    if (!reference) failFormula('#N/A')
    const info = context.text(context.scalar(0)).toLowerCase(), cell = reference.sheet.cells[`${reference.row}:${reference.column}`], value = context.read(reference.sheet, reference.row, reference.column)
    if (info === 'address') return `$${columnName(reference.column)}$${reference.row + 1}`
    if (info === 'col') return reference.column + 1
    if (info === 'row') return reference.row + 1
    if (info === 'contents') return value
    if (info === 'type') return value === null ? 'b' : typeof value === 'string' ? 'l' : 'v'
    if (info === 'format') return formatCode(cell?.style.numberFormat)
    if (info === 'color') return Number(/\[(?:red|红色|color(?:3|[0-9]+))\]/i.test(cell?.style.numberFormat.split(';')[1] ?? ''))
    if (info === 'parentheses') return Number(/\(/.test(cell?.style.numberFormat.split(';')[1] ?? ''))
    if (info === 'prefix') return typeof value !== 'string' ? '' : cell?.style.horizontal === 'right' ? '"' : cell?.style.horizontal === 'center' ? '^' : "'"
    if (info === 'protect') return Number(cell?.style.metadata?.locked !== false)
    if (info === 'filename') return formulaError('#VALUE!')
    if (info === 'width') {
      const sheet = reference.sheet, span = sheet.columnWidthSpans?.find(span => span.start <= reference.column && span.end >= reference.column)
      const width = span?.value ?? sheet.columnWidths[reference.column] ?? sheet.defaultColumnWidth ?? 80
      return formulaArray(1, 2, [width, sheet.columnWidths[reference.column] === undefined && span === undefined])
    }
    return formulaError('#VALUE!')
  }
  if (name !== 'GETPIVOTDATA') return undefined
  formulaArity(context, 2, 254)
  if (context.count % 2) failFormula('#VALUE!')
  const reference = context.reference(1)
  if (!reference || reference.rows !== 1 || reference.columns !== 1) failFormula('#VALUE!')
  const requested = normalizeField(context.text(context.scalar(0))), pairs: Array<[string, FormulaValue]> = []
  for (let index = 2; index < context.count; index += 2) pairs.push([context.text(context.scalar(index)).toLowerCase(), context.scalar(index + 1)])
  const pivot = context.workbook.pivotTables?.find(pivot => pivot.anchor.subUnitId === reference.sheet.id && pivot.outputRange
    && reference.row >= pivot.outputRange.startRow && reference.row <= pivot.outputRange.endRow
    && reference.column >= pivot.outputRange.startCol && reference.column <= pivot.outputRange.endCol)
  if (pivot) {
    const source = context.workbook.sheets.find(sheet => sheet.id === pivot.source.subUnitId)
    if (!source || !context.readable(source, pivot.source.range)) return formulaError('#REF!')
    const values = pivot.fields.filter(field => field.area === 'value' && (normalizeField(field.name) === requested || normalizeField(field.displayName ?? '') === requested || field.id.toLowerCase() === requested))
    const value = values[0]
    if (!value) return formulaError('#REF!')
    const filters = new Map<string, FormulaValue>()
    for (const [name, item] of pairs) {
      const field = pivot.fields.find(field => field.area !== 'value' && (field.name.toLowerCase() === name || field.displayName?.toLowerCase() === name || field.id.toLowerCase() === name))
      if (!field || item === null || isFormulaError(item)) return formulaError('#REF!')
      filters.set(field.id, item)
    }
    const matches = Object.entries(pivot.drillDownMap ?? {}).filter(([, entry]) => entry.valueFieldId === value.id
      && Object.entries(entry.fieldFilters).every(([id, item]) => filters.has(id) && sameItem(filters.get(id)!, item))
      && [...filters].every(([id, item]) => pivot.fields.find(field => field.id === id)?.area === 'filter'
        || Object.hasOwn(entry.fieldFilters, id) && sameItem(item, entry.fieldFilters[id]!)))
    const hit = matches[0]
    if (!hit) return formulaError('#REF!')
    const [row, column] = hit[0].split(':').map(Number)
    return Number.isSafeInteger(row) && Number.isSafeInteger(column) ? context.read(reference.sheet, row!, column!) : formulaError('#REF!')
  }
  // Import adapters may retain a visible report before a native PivotCache is normalized.
  return visiblePivotGet({ text: (row, column) => { const value = context.read(reference.sheet, row, column); return isFormulaError(value) ? value.code : context.text(value) },
    value: (row, column) => context.read(reference.sheet, row, column), leftPadding: (row, column) => reference.sheet.cells[`${row}:${column}`]?.style.indent ?? 0 },
    { startRow: reference.row, startColumn: reference.column, endRow: reference.row, endColumn: reference.column }, requested,
    pairs.map(([name, value]) => [name, context.text(value)])) ?? formulaError('#REF!')
}
function sameItem(left: FormulaValue, right: FormulaValue): boolean {
  return typeof left === 'string' && typeof right === 'string' ? left.toLowerCase() === right.toLowerCase() : left === right
}
