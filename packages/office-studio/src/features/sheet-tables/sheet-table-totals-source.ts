import type { SheetCellStylePatch, SheetTableColumn, SheetTableModel, SheetTableTotalsCellSource, SheetTableTotalsRowSource, SpreadsheetCell, WorkbookModel } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { normalizeSheetTableColumnPublicSource } from './sheet-table-column-source.ts'
import { rewriteFormulaImportCell } from '../formula/formula-import-context.ts'
import { conditionalFormatUtf8Size } from '../conditional-formatting/conditional-format-source-budget.ts'
import { sheetTableTotalsFormula } from './sheet-table-totals.ts'
import { normalizeSheetStyleInput } from '../sheet-workbench/sheet-style-inheritance.ts'

const object = (value: unknown): value is Record<string, unknown> => value !== null && typeof value === 'object' && !Array.isArray(value)
const formula = (table: SheetTableModel, column: SheetTableColumn): string | null => sheetTableTotalsFormula(table, column) || null
function invalid(): never { throw new TypeError('TABLE_TOTALS_SOURCE_INVALID: 隐藏汇总行来源不匹配当前列、公式或坐标。') }
function sourceRecord(value: unknown): value is Record<string, unknown> {
  return object(value) && [Object.prototype, null].includes(Object.getPrototypeOf(value)) && !Object.getOwnPropertySymbols(value).length
    && Object.values(Object.getOwnPropertyDescriptors(value)).every(descriptor => descriptor.enumerable && 'value' in descriptor)
}
function matches(source: SheetTableTotalsCellSource, table: SheetTableModel, column: SheetTableColumn): boolean {
  return (source.columnFormula ?? null) === formula(table, column) && (source.formulaIsArray ?? false) === (column.totalsRowFormulaIsArray ?? false)
}

/** These owned records participate in formula/resource rewrites, never in
 * worksheet data, rendering, DV scans or physical cell deletion. */
export function sheetTableTotalsSourceCells(workbook: WorkbookModel, sheetId: string): SpreadsheetCell[] {
  return (workbook.tables ?? []).filter(table => table.sheetId === sheetId).flatMap(table => Object.values(table.totalsRowSource?.columns ?? {}).map(source => source.cell))
}

export function captureSheetTableTotalsStyleDependencies(workbook: WorkbookModel, cell: SpreadsheetCell): Record<string, SheetCellStylePatch> {
  return Object.fromEntries([cell.authoredStyleReference, cell.themeStyle].filter((value): value is string => typeof value === 'string').map(reference => {
    const source = Object.hasOwn(workbook.styles ?? {}, reference) ? workbook.styles![reference] : undefined
    if (!source) throw new Error(`TABLE_TOTALS_STYLE_MISSING: 找不到汇总格样式${reference}。`)
    return [reference, cloneModel(source)]
  }))
}

/** Office parsing starts a new style identity space; collisions are aliased.
 * Internal adoption retains current author edits to an existing live binding. */
export function hydrateSheetTableTotalsStyleDependencies(workbook: WorkbookModel, aliasConflicts = false): void {
  const imported = new Map<string, Array<{ definition: string; target: string }>>()
  for (const table of workbook.tables ?? []) for (const source of Object.values(table.totalsRowSource?.columns ?? {})) {
    const styles: Record<string, SheetCellStylePatch> = Object.create(null)
    for (const [name, definition] of Object.entries(source.styles ?? {})) {
      let target = name, index = 1
      const serialized = JSON.stringify(definition), shared = aliasConflicts ? imported.get(name)?.find(entry => entry.definition === serialized)?.target : undefined
      if (shared !== undefined) target = shared
      else if (aliasConflicts && Object.hasOwn(workbook.styles ?? {}, name) && JSON.stringify(workbook.styles![name]) !== serialized) {
        while (Object.hasOwn(workbook.styles ?? {}, target)) target = `${name}-footer-${index++}`
      }
      workbook.styles ??= Object.create(null)
      if (!Object.hasOwn(workbook.styles, target)) Object.defineProperty(workbook.styles, target, { value: cloneModel(definition), enumerable: true, configurable: true, writable: true })
      if (aliasConflicts && shared === undefined) { const entries = imported.get(name) ?? []; entries.push({ definition: serialized, target }); imported.set(name, entries) }
      styles[target] = cloneModel(workbook.styles[target]!)
      if (source.cell.authoredStyleReference === name) source.cell.authoredStyleReference = target
      if (source.cell.themeStyle === name) source.cell.themeStyle = target
    }
    if (Object.keys(styles).length) source.styles = styles
  }
}

/** Hidden footer cells are current author content, not a second formula tree.
 * Their formula/array baseline must match the current authoritative column. */
export function normalizeSheetTableTotalsRowSource(value: unknown, table: SheetTableModel): SheetTableTotalsRowSource {
  if (!sourceRecord(value) || value.version !== 1 || !sourceRecord(value.columns) || table.showTotalsRow
    || Object.keys(value).some(key => !['version', 'columns'].includes(key)) || Object.keys(value.columns).length > table.columns.length
    || table.range.endRow + 1 >= 1_048_576) invalid()
  let sourceBytes = '{"version":1,"columns":{}}'.length
  const columns: Array<[string, SheetTableTotalsCellSource]> = []
  for (const [id, raw] of Object.entries(value.columns)) {
    const index = table.columns.findIndex(column => column.id === id)
    if (index < 0 || !sourceRecord(raw) || Object.keys(raw).some(key => !['cell', 'styles', 'columnFormula', 'formulaIsArray'].includes(key)) || !sourceRecord(raw.cell)
      || raw.columnFormula !== undefined && raw.columnFormula !== null && typeof raw.columnFormula !== 'string'
      || raw.formulaIsArray !== undefined && typeof raw.formulaIsArray !== 'boolean') invalid()
    const row = table.range.endRow + 1, col = table.range.startCol + index, cell = raw.cell
    if (cell.row !== row || cell.col !== col || cell.id !== `${row}:${col}` || !object(cell.style)
      || cell.value !== null && typeof cell.value !== 'string' && typeof cell.value !== 'boolean' && !(typeof cell.value === 'number' && Number.isFinite(cell.value))
      || cell.formula !== null && typeof cell.formula !== 'string' || typeof cell.display !== 'string') invalid()
    const checked = normalizeSheetTableColumnPublicSource({ dataType: 'none', meta: { source: raw }, style: {} }).meta.source
    // The finite JSON boundary and explicit cell discriminants admit this DTO.
    const source = checked as SheetTableTotalsCellSource
    const marker = source.cell.metadata?.nativeFormula
    const currentArray = object(marker) && marker.type === 'array' && marker.formula === source.cell.formula
    if (currentArray !== (source.formulaIsArray ?? false)) invalid()
    if (source.styles !== undefined) {
      if (!object(source.styles) || Object.keys(source.styles).length > 2) invalid()
      for (const [name, style] of Object.entries(source.styles)) {
        if (!name || name !== source.cell.authoredStyleReference && name !== source.cell.themeStyle || !object(style)) invalid()
        const normalized = normalizeSheetStyleInput(style)
        if (!normalized || typeof normalized === 'string') invalid()
        source.styles[name] = normalized
      }
    }
    for (const reference of [source.cell.authoredStyleReference, source.cell.themeStyle]) if (typeof reference === 'string' && !Object.hasOwn(source.styles ?? {}, reference)) invalid()
    if (!matches(source, table, table.columns[index]!) || (source.cell.formula || null) !== (source.columnFormula ?? null)) invalid()
    sourceBytes += Number(columns.length > 0) + conditionalFormatUtf8Size(JSON.stringify(id)) + 1 + conditionalFormatUtf8Size(JSON.stringify(source), 16 * 1024 * 1024 - sourceBytes)
    if (sourceBytes > 16 * 1024 * 1024) throw new RangeError('TABLE_TOTALS_SOURCE_LIMIT: 隐藏汇总行超过16MiB。')
    columns.push([id, source])
  }
  return { version: 1, columns: Object.fromEntries(columns) }
}

/** Invoke only after a controlled reference/structure rewrite. Author formula
 * edits must explicitly replace their source through the normal cell path. */
export function reconcileSheetTableTotalsRowSources(candidate: WorkbookModel, original: WorkbookModel, copiedTables: ReadonlyMap<string, string> = new Map(), deferTableId?: string): void {
  for (const table of candidate.tables ?? []) {
    const source = table.totalsRowSource
    if (!source) continue
    const copiedFrom = copiedTables.get(table.id), before = original.tables?.find(item => item.id === (copiedFrom ?? table.id))
    if (!before || table.showTotalsRow) invalid()
    const entries: Array<[string, SheetTableTotalsCellSource]> = []
    for (const [id, saved] of Object.entries(source.columns)) {
      const index = table.columns.findIndex(column => column.id === id)
      if (index < 0) continue // The author deleted that stable column.
      const column = table.columns[index]!, previous = copiedFrom ? before.columns[index] : before.columns.find(column => column.id === id)
      if (!previous || !matches(saved, before, previous) && !matches(saved, table, column)) throw new Error('TABLE_TOTALS_SOURCE_STALE: 隐藏汇总行公式来源已改变，操作未发布。')
      const next = cloneModel(saved), currentFormula = formula(table, column)
      if (!matches(saved, table, column)) {
        if ((next.cell.formula || null) !== (saved.columnFormula ?? null) && (next.cell.formula || null) !== currentFormula) invalid()
        if (currentFormula) { if (next.cell.formula !== currentFormula) rewriteFormulaImportCell(next.cell, currentFormula) }
        else if (next.cell.formula) throw new Error('TABLE_TOTALS_SOURCE_STALE: 不能由结构操作静默删除隐藏汇总公式。')
        next.columnFormula = currentFormula; next.formulaIsArray = column.totalsRowFormulaIsArray ?? false
      }
      next.cell.row = table.range.endRow + 1; next.cell.col = table.range.startCol + index; next.cell.id = `${next.cell.row}:${next.cell.col}`
      entries.push([id, next])
    }
    if (entries.length) {
      const result: SheetTableTotalsRowSource = { version: 1, columns: Object.fromEntries(entries) }
      table.totalsRowSource = table.id === deferTableId ? result : normalizeSheetTableTotalsRowSource(result, table)
    }
    else delete table.totalsRowSource
  }
}
