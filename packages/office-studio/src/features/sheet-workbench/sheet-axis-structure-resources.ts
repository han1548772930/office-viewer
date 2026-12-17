import { SheetDataValidationTypes, isSheetListValidation } from '../../domain/sheet-validation-types.ts'
import { mapSparklineReferences } from '../sparkline/sparkline-references.ts'
import { readSheetFreeze, setSheetFreeze, normalizeSheetFreeze } from '../../domain/sheet-freeze.ts'
import type { CellRange, ChartModel, SheetAutoFilter, SheetConditionalFormatRule, SheetDataValidationRule, SheetTableModel, SpreadsheetCell, SpreadsheetSheet, WorkbookModel } from '../../domain/model.ts'
import { SheetAxes, SheetAxisEditKinds, sheetAxisEditSegments, sheetAxisInsertionEdit, sheetAxisMaximum, sheetRangeAxisInterval, sheetRangeWithAxisInterval,
  transformSheetAxisRange, transformSheetAxisReferenceInterval, type SheetAxisEdit } from '../../domain/sheet-axis-structure.ts'
import { conditionalFormatFormulaAnchor, mapConditionalFormatFormulas } from '../conditional-formatting/conditional-format-formulas.ts'
import { sheetValidationFormulaAnchor, sheetValidationUsesRelativeAnchor } from '../sheet-validation/validation-formulas.ts'
import { transformFormulaReferenceAreasForAxisEdit, translateFormulaReferenceAreas } from '../formula/formula-reference-areas.ts'
import { rewriteFormulaImportCell } from '../formula/formula-import-context.ts'
import { indexFormulaDefinedNames, resolveFormulaDefinedName, rewriteWorkbookFormulaDefinedNames } from '../formula/formula-defined-names.ts'
import { remapCopiedFormulaTableReferences } from '../formula/formula-table-copy.ts'
import { parseSheetHyperlinkTarget } from './sheet-hyperlink.ts'
import { rewriteWorkbookTableReferences } from './sheet-table-config-resources.ts'
import { formatProtectionRange } from '../sheet-protection/range-protection.ts'
import { transformSheetImagesForAxisEdit } from '../sheet-images/sheet-image-structure.ts'
import { copySheetCellImage } from '../sheet-images/sheet-image-model.ts'
import { sheetClipboardObjectAxes } from './sheet-clipboard-object-geometry.ts'
import { reconcileSlicerConnectionResources } from '../slicer/slicer-connections-lifecycle.ts'
import { refreshPivotSourceWorksheetOutputs, transformWorkbookPivotSourceReports } from '../pivot/services/pivot-source-lifecycle.ts'
import { synchronizeLinkedPivotChartReports } from '../pivot/services/pivot-chart-report-lifecycle.ts'
import { transformSheetOutlineForAxisEdit } from '../sheet-outline/sheet-outline-structure.ts'
import { sheetTableTotalsSourceCells, reconcileSheetTableTotalsRowSources } from '../sheet-tables/sheet-table-totals-source.ts'
import { transformWorkbookPrintAxisResources, rewriteWorksheetNativePrintReferences } from '../sheet-print/sheet-print-resources.ts'

import { transformWorksheetSortState } from '../sheet-sort-filter/worksheet-sort-structure.ts'

const object = (value: unknown): Record<string, unknown> | undefined => value !== null && typeof value === 'object' && !Array.isArray(value)
  ? value as Record<string, unknown> : undefined
const referenceFormula = (formula: string, owner: string | undefined, target: string, edit: SheetAxisEdit): string => transformFormulaReferenceAreasForAxisEdit(formula, edit, owner, target)

function axisMapper(edit: SheetAxisEdit) {
  const segments = sheetAxisEditSegments(edit)
  return (index: number): number | undefined => {
    const segment = segments.find(item => index >= item.start && index <= item.end)
    return segment ? index + segment.offset : undefined
  }
}
function inverseAxisIndex(index: number, edit: SheetAxisEdit): number | undefined {
  const segment = sheetAxisEditSegments(edit).find(item => index >= item.start + item.offset && index <= item.end + item.offset)
  return segment ? index - segment.offset : undefined
}
function copiedRanges(ranges: readonly CellRange[], edit: SheetAxisEdit): CellRange[] {
  if (edit.kind !== SheetAxisEditKinds.Copy) return []
  return ranges.flatMap(range => {
    const interval = sheetRangeAxisInterval(range, edit.axis), start = Math.max(interval.start, edit.start), end = Math.min(interval.end, edit.start + edit.count - 1)
    return start <= end ? [sheetRangeWithAxisInterval(range, edit.axis, { start: edit.destination + start - edit.start, end: edit.destination + end - edit.start })] : []
  })
}
function singleResourceRange(range: CellRange, edit: SheetAxisEdit, label: string): CellRange | undefined {
  const ranges = transformSheetAxisRange(range, edit)
  if (ranges.length > 1) throw new Error(`${label}需要连续范围，当前移动会将它拆开。请移动完整范围或在范围内部调整。`)
  return ranges[0]
}
function mapOrigin(origin: { row: number; col: number }, ranges: readonly CellRange[], edit: SheetAxisEdit) {
  const originalIndex = edit.axis === SheetAxes.Row ? origin.row : origin.col, mapped = axisMapper(edit)(originalIndex)
  if (mapped !== undefined) return { source: { ...origin }, target: edit.axis === SheetAxes.Row ? { ...origin, row: mapped } : { ...origin, col: mapped } }
  const first = ranges[0]!
  const target = { row: first.startRow, col: first.startCol }, sourceIndex = inverseAxisIndex(edit.axis === SheetAxes.Row ? target.row : target.col, edit)
  if (sourceIndex === undefined) throw new Error('无法确定范围资源删除后的公式起点。')
  return { source: edit.axis === SheetAxes.Row ? { ...target, row: sourceIndex } : { ...target, col: sourceIndex }, target }
}
function conditionalForEdit(rule: SheetConditionalFormatRule, owner: string, target: string, edit: SheetAxisEdit, local: boolean): SheetConditionalFormatRule[] {
  const ranges = local ? rule.ranges.flatMap(range => transformSheetAxisRange(range, edit)) : rule.ranges.map(range => ({ ...range }))
  if (!ranges.length) return []
  const origin = conditionalFormatFormulaAnchor(rule), rebased = origin && local ? mapOrigin(origin, ranges, edit) : undefined
  const next = mapConditionalFormatFormulas(rule, formula => referenceFormula(rebased && origin
    ? translateFormulaReferenceAreas(formula, rebased.source.row - origin.row, rebased.source.col - origin.col) : formula, owner, target, edit))
  next.ranges = ranges
  if (rebased) next.formulaAnchor = { ...rebased.target }
  const copy = local ? copiedRanges(rule.ranges, edit) : []
  if (!copy.length || !origin || edit.kind !== SheetAxisEditKinds.Copy) return [next]
  const first = copy[0]!, source = edit.axis === SheetAxes.Row
    ? { row: edit.start + first.startRow - edit.destination, col: first.startCol }
    : { row: first.startRow, col: edit.start + first.startCol - edit.destination }
  const movedSource = mapOrigin(source, ranges, edit).target, copiedOrigin = { row: first.startRow, col: first.startCol }
  const duplicate = mapConditionalFormatFormulas(rule, formula => translateFormulaReferenceAreas(referenceFormula(
    translateFormulaReferenceAreas(formula, source.row - origin.row, source.col - origin.col), owner, target, edit),
    copiedOrigin.row - movedSource.row, copiedOrigin.col - movedSource.col))
  duplicate.id = `cf-${crypto.randomUUID()}`
  duplicate.ranges = copy
  duplicate.formulaAnchor = copiedOrigin
  return [next, duplicate]
}
function validationForEdit(rule: SheetDataValidationRule, owner: string, target: string, edit: SheetAxisEdit, local: boolean): SheetDataValidationRule[] {
  const ranges = local ? rule.ranges.flatMap(range => transformSheetAxisRange(range, edit)) : rule.ranges.map(range => ({ ...range }))
  if (!ranges.length) return []
  const origin = sheetValidationFormulaAnchor(rule)
  // Literal list entries and checkbox labels are data. Their range/formula
  // references still follow structural edits, without a per-cell rebase.
  const relative = sheetValidationUsesRelativeAnchor(rule)
  const rebased = relative && local && origin ? mapOrigin(origin, ranges, edit) : undefined
  const transform = (formula: string | undefined) => formula === undefined ? undefined : rule.type === SheetDataValidationTypes.Checkbox ? formula
    : referenceFormula(rebased && origin ? translateFormulaReferenceAreas(formula, rebased.source.row - origin.row, rebased.source.col - origin.col) : formula, owner, target, edit)
  const formula1 = transform(rule.formula1), formula2 = transform(rule.formula2)
  const next = { ...rule, ranges, formula1, formula2, ...(rebased ? { formulaAnchor: { ...rebased.target } } : {}) }, copy = local ? copiedRanges(rule.ranges, edit) : []
  if (!copy.length || edit.kind !== SheetAxisEditKinds.Copy) return [next]
  const oldCopyIndex = edit.start + (edit.axis === SheetAxes.Row ? copy[0]!.startRow : copy[0]!.startCol) - edit.destination
  const movedCopyIndex = axisMapper(edit)(oldCopyIndex)!
  const delta = (edit.axis === SheetAxes.Row ? copy[0]!.startRow : copy[0]!.startCol) - movedCopyIndex
  const copyFormula = (formula: string | undefined) => formula === undefined || rule.type === SheetDataValidationTypes.Checkbox ? formula
    : translateFormulaReferenceAreas(formula, edit.axis === SheetAxes.Row ? delta : 0, edit.axis === SheetAxes.Column ? delta : 0)
  const copiedAnchor = relative && rebased ? { row: rebased.target.row + (edit.axis === SheetAxes.Row ? delta : 0), col: rebased.target.col + (edit.axis === SheetAxes.Column ? delta : 0) } : undefined
  return [next, { ...next, id: `dv-${crypto.randomUUID()}`, ranges: copy, formula1: copyFormula(formula1), formula2: copyFormula(formula2),
    ...(copiedAnchor ? { formulaAnchor: copiedAnchor } : {}) }]
}

export function transformSheetAutoFilterForAxisEdit(filter: SheetAutoFilter | undefined, edit: SheetAxisEdit): SheetAutoFilter | undefined {
  if (!filter) return undefined
  const range = singleResourceRange(filter.range, edit, '自动筛选')
  if (!range) return undefined
  const map = axisMapper(edit), columns: SheetAutoFilter['columns'] = {}
  for (const [column, criterion] of Object.entries(filter.columns)) {
    const mapped = edit.axis === SheetAxes.Column ? map(Number(column)) : Number(column)
    if (mapped !== undefined && mapped >= range.startCol && mapped <= range.endCol) columns[mapped] = structuredClone(criterion)
  }
  return { ...filter, range, columns, filteredRows: edit.axis === SheetAxes.Row
    ? filter.filteredRows.flatMap(row => { const mapped = map(row); return mapped === undefined ? [] : [mapped] }) : [...filter.filteredRows] }
}
function transformedTableColumns(table: SheetTableModel, range: CellRange, edit: SheetAxisEdit): SheetTableModel['columns'] {
  if (edit.axis !== SheetAxes.Column) return table.columns.map(column => ({ ...column }))
  const map = axisMapper(edit), columns = new Map<number, SheetTableModel['columns'][number]>()
  table.columns.forEach((column, index) => { const position = map(table.range.startCol + index); if (position !== undefined) columns.set(position, { ...column }) })
  const names = new Set(table.columns.map(column => column.name.toLowerCase()))
  return Array.from({ length: range.endCol - range.startCol + 1 }, (_value, index) => {
    const existing = columns.get(range.startCol + index)
    if (existing) return existing
    let sequence = index + 1, name = `Column${sequence}`
    while (names.has(name.toLowerCase())) { sequence++; name = `Column${sequence}` }
    names.add(name.toLowerCase())
    return { id: `table-column-${crypto.randomUUID()}`, name }
  })
}
function tableForEdit(table: SheetTableModel, edit: SheetAxisEdit): SheetTableModel[] {
  const insertion = sheetAxisInsertionEdit(edit), interval = sheetRangeAxisInterval(table.range, edit.axis)
  // Table definitions are authored content even when the worksheet has no
  // materialized cells at their far edge. Generic range clipping cannot own
  // the decision to discard their columns, public metadata or native source.
  if (insertion?.kind === SheetAxisEditKinds.Insert && interval.end >= insertion.start && interval.end + insertion.count >= sheetAxisMaximum(edit.axis)) {
    throw new RangeError(`TABLE_AXIS_LIMIT: ${edit.kind === SheetAxisEditKinds.Copy ? '复制' : '插入'}会把表格“${table.name}”推过Office${edit.axis === SheetAxes.Row ? '行' : '列'}上限，原表格保持不变。`)
  }
  const range = singleResourceRange(table.range, edit, `表格“${table.name}”`)
  if (!range) return []
  if (edit.kind === SheetAxisEditKinds.Move && edit.axis === SheetAxes.Row && table.showHeaderRow && table.range.startRow >= edit.start
    && table.range.startRow < edit.start + edit.count && table.range.endRow >= edit.start + edit.count) {
    throw new Error(`移动会将表格“${table.name}”的表头与数据拆开。请一起移动表格。`)
  }
  const next = { ...table, range, columns: transformedTableColumns(table, range, edit),
    ...(table.totalsRowSource ? { totalsRowSource: structuredClone(table.totalsRowSource) } : {}),
    autoFilter: table.autoFilter === null ? null : transformSheetAutoFilterForAxisEdit(table.autoFilter, edit) }
  if (next.sortInfo) next.sortInfo = { ...next.sortInfo, criteria: next.sortInfo.criteria.filter(criterion => next.columns.some(column => column.id === criterion.columnId)) }
  const copies = copiedRanges([table.range], edit)
  if (edit.kind !== SheetAxisEditKinds.Copy || interval.start < edit.start || interval.end >= edit.start + edit.count || !copies[0]) return [next]
  const copied = copies[0]
  if (sheetRangeAxisInterval(copied, edit.axis).end >= sheetAxisMaximum(edit.axis)) throw new RangeError('TABLE_AXIS_LIMIT: 新复制的表格超出Office行列上限，原表格保持不变。')
  if (copied.startRow <= range.endRow && copied.endRow >= range.startRow && copied.startCol <= range.endCol && copied.endCol >= range.startCol) return [next]
  const duplicate: SheetTableModel = { ...structuredClone(table), id: `table-${crypto.randomUUID()}`, name: table.name,
    range: copied }
  duplicate.columns = duplicate.columns.map(column => ({ ...column, id: `table-column-${crypto.randomUUID()}` }))
  if (duplicate.totalsRowSource) duplicate.totalsRowSource.columns = Object.fromEntries(table.columns.flatMap((column, index) => {
    const source = duplicate.totalsRowSource!.columns[column.id]; return source ? [[duplicate.columns[index]!.id, source]] : []
  }))
  if (duplicate.sortInfo) duplicate.sortInfo = { ...duplicate.sortInfo, criteria: duplicate.sortInfo.criteria.flatMap(criterion => {
    const column = duplicate.columns[table.columns.findIndex(column => column.id === criterion.columnId)]
    return column ? [{ ...criterion, columnId: column.id }] : []
  }) }
  if (duplicate.autoFilter) {
    const delta = edit.destination - edit.start
    duplicate.autoFilter.range = sheetRangeWithAxisInterval(duplicate.autoFilter.range, edit.axis,
      { start: sheetRangeAxisInterval(duplicate.autoFilter.range, edit.axis).start + delta, end: sheetRangeAxisInterval(duplicate.autoFilter.range, edit.axis).end + delta })
    if (edit.axis === SheetAxes.Column) duplicate.autoFilter.columns = Object.fromEntries(Object.entries(duplicate.autoFilter.columns).map(([column, criterion]) => [Number(column) + delta, criterion]))
    else duplicate.autoFilter.filteredRows = duplicate.autoFilter.filteredRows.map(row => row + delta)
  }
  return [next, duplicate]
}

function chartForEdit(chart: ChartModel, edit: SheetAxisEdit): ChartModel | undefined {
  const range = singleResourceRange(chart.source.range, edit, '图表数据源')
  if (!range) return undefined
  const fieldAxis = chart.source.orientation === 'rows' ? SheetAxes.Row : SheetAxes.Column, map = axisMapper(edit)
  const before = sheetRangeAxisInterval(chart.source.range, fieldAxis).start, after = sheetRangeAxisInterval(range, fieldAxis).start
  const field = (value: number): number | undefined => { const position = fieldAxis === edit.axis ? map(before + value) : before + value; return position === undefined ? undefined : position - after }
  const categoryField = field(chart.categoryField)
  if (categoryField === undefined || categoryField < 0) throw new Error('删除会移除图表分类字段，请先调整图表的数据绑定。')
  const valueFields = chart.valueFields.flatMap(value => { const mapped = field(value); return mapped === undefined ? [] : [mapped] })
  const seriesToCategory = chart.seriesToCategory ? Object.fromEntries(Object.entries(chart.seriesToCategory).flatMap(([series, categories]) => {
    const mapped = field(Number(series))
    return mapped === undefined ? [] : [[mapped, categories.flatMap(category => { const next = field(category); return next === undefined ? [] : [next] })]]
  })) : undefined
  return { ...chart, source: { ...chart.source, range }, categoryField, valueFields, seriesToCategory, revision: chart.revision + 1 }
}
// Cell-band edits reuse these continuous-resource semantics when the whole resource lies in the band.
export { tableForEdit as transformSheetTableForAxisEdit, chartForEdit as transformSheetChartForAxisEdit }
function internalHyperlink(value: string, original: WorkbookModel, targetId: string, edit: SheetAxisEdit): string {
  const target = parseSheetHyperlinkTarget(value, original)
  if (target?.type !== 'internal' || target.definedNameId || target.unitId && target.unitId !== original.id || target.sheetId !== targetId) return value
  const interval = transformSheetAxisReferenceInterval(sheetRangeAxisInterval(target.range, edit.axis), edit)
  const address = interval ? formatProtectionRange(sheetRangeWithAxisInterval(target.range, edit.axis, interval)) : '#REF!'
  if (value.slice(1).includes('=')) { const params = new URLSearchParams(value.slice(1)); params.set('range', address); return `#${params}` }
  return `${value.slice(0, value.lastIndexOf('!') + 1)}${address}`
}

/** Insertion references already ran for every owner. Copies now translate from
 * the moved original footprint, matching the outer planner's real-cell pass. */
function copyAxisTableFormulaResources(workbook: WorkbookModel, original: WorkbookModel, copiedTables: ReadonlyMap<string, string>,
  definedNames: ReturnType<typeof indexFormulaDefinedNames>): void {
  const tables = new Map(workbook.tables?.map(table => [table.id, table]))
  const originals = new Map(original.tables?.map(table => [table.id, table]))
  const sheets = new Map(original.sheets.map(sheet => [sheet.name.toLowerCase(), sheet.id]))
  const names = new Map([...copiedTables].map(([id, source]) => [originals.get(source)!.name, tables.get(id)!.name]))
  const remap = (formula: string, ownerSheetId: string) => remapCopiedFormulaTableReferences(formula, names, {
    bareNameIsTable: (name, qualifier) => {
      const owner = qualifier === undefined ? ownerSheetId : sheets.get(qualifier.toLowerCase())
      return owner !== undefined && resolveFormulaDefinedName(definedNames, name, owner) === undefined
    },
  })
  for (const [id, sourceId] of copiedTables) {
    const table = tables.get(id)!, before = originals.get(sourceId)!, moved = tables.get(sourceId)!
    const rowDelta = table.range.startRow - moved.range.startRow, colDelta = table.range.startCol - moved.range.startCol
    const rename = (formula: string) => remap(formula, before.sheetId)
    const translate = (formula: string) => rename(translateFormulaReferenceAreas(formula, rowDelta, colDelta))
    const rebindCalculatedColumn = (cell: SpreadsheetCell, index = cell.col - table.range.startCol): void => {
      const marker = object(cell.metadata?.tableCalculatedColumn)
      if (marker?.tableId === before.id && marker.formula === cell.formula && marker.columnId === before.columns[index]?.id) {
        cell.metadata = { ...cell.metadata, tableCalculatedColumn: { ...marker, tableId: table.id, columnId: table.columns[index]!.id } }
      }
    }
    const sheet = workbook.sheets.find(sheet => sheet.id === table.sheetId)!
    for (const cell of Object.values(sheet.cells)) {
      if (cell.row < table.range.startRow || cell.row > table.range.endRow || cell.col < table.range.startCol || cell.col > table.range.endCol) continue
      // The outer copies loop owns the one relative A1 translation for these
      // physical cells. Only table bindings and proven identities change here.
      if (cell.formula) rewriteFormulaImportCell(cell, rename(cell.formula))
      if (cell.sparkline) cell.sparkline = mapSparklineReferences(cell.sparkline, rename)
      rebindCalculatedColumn(cell)
    }
    for (const column of table.columns) for (const key of ['formula', 'totalsRowFormula'] as const) {
      const formula = column[key]; if (typeof formula === 'string') column[key] = translate(formula)
    }
    const columnIndexes = new Map(table.columns.map((column, index) => [column.id, index]))
    for (const [columnId, saved] of Object.entries(table.totalsRowSource?.columns ?? {})) {
      if (saved.cell.formula) rewriteFormulaImportCell(saved.cell, translate(saved.cell.formula))
      if (saved.cell.sparkline) saved.cell.sparkline = mapSparklineReferences(saved.cell.sparkline, translate)
      if (saved.cell.image) saved.cell.image = copySheetCellImage(saved.cell.image)
      // Reconciliation owns virtual row/column relocation, after this formula
      // rewrite has retained the old columnFormula as its provenance proof.
      rebindCalculatedColumn(saved.cell, columnIndexes.get(columnId)!)
    }
  }
  const copiedHosts = new Set([...copiedTables.keys()].map(id => tables.get(id)!.sheetId))
  for (const sheet of workbook.sheets) {
    if (!copiedHosts.has(sheet.id)) continue
    const before = original.sheets.find(before => before.id === sheet.id)!
    const conditionalIds = new Set(before.conditionalFormats?.map(rule => rule.id)), validationIds = new Set(before.dataValidations?.map(rule => rule.id))
    // Conditional/DV copy helpers already own their one relative translation.
    // Only newly copied rule identities receive the copied table bindings.
    sheet.conditionalFormats = sheet.conditionalFormats?.map(rule => conditionalIds.has(rule.id) ? rule
      : mapConditionalFormatFormulas(rule, formula => remap(formula, before.id)))
    sheet.dataValidations = sheet.dataValidations?.map(rule => {
      if (validationIds.has(rule.id) || rule.type === SheetDataValidationTypes.Checkbox) return rule
      const transform = (formula: string | undefined) => !formula || isSheetListValidation(rule.type) && !formula.trimStart().startsWith('=')
        ? formula : remap(formula, before.id)
      return { ...rule, formula1: transform(rule.formula1), formula2: transform(rule.formula2) }
    })
  }
}
function axisCopiedTableName(source: string, sequence: number): string {
  const suffix = `_${sequence}`
  let base = source.slice(0, 255 - suffix.length)
  const last = base.charCodeAt(base.length - 1)
  if (last >= 0xd800 && last <= 0xdbff) base = base.slice(0, -1)
  return base + suffix
}
/** Update typed resources and formula-bearing fields against the same original coordinates. */
export function transformWorkbookAxisResources(workbook: WorkbookModel, original: WorkbookModel, target: SpreadsheetSheet, edit: SheetAxisEdit): void {
  transformWorkbookPrintAxisResources(workbook, original, target.id, edit)
  for (const sheet of workbook.sheets) {
    rewriteWorksheetNativePrintReferences(sheet, formula => referenceFormula(formula, sheet.name, target.name, edit))
    const before = original.sheets.find(item => item.id === sheet.id)!, local = sheet.id === target.id
    sheet.conditionalFormats = before.conditionalFormats?.flatMap(rule => conditionalForEdit(rule, sheet.name, target.name, edit, local))
    sheet.dataValidations = before.dataValidations?.flatMap(rule => validationForEdit(rule, sheet.name, target.name, edit, local))
    for (const cell of Object.values(sheet.cells)) {
      if (cell.formula) rewriteFormulaImportCell(cell, referenceFormula(cell.formula, sheet.name, target.name, edit))
      if (cell.sparkline) cell.sparkline = mapSparklineReferences(cell.sparkline, text => referenceFormula(text, sheet.name, target.name, edit))
      if (cell.hyperlink) cell.hyperlink = internalHyperlink(cell.hyperlink, original, target.id, edit)
      if (cell.richText) cell.richText = cell.richText.map(run => typeof run.hyperlink === 'string' ? { ...run, hyperlink: internalHyperlink(run.hyperlink, original, target.id, edit) } : run)
    }
    if (!local) continue
    sheet.autoFilter = transformSheetAutoFilterForAxisEdit(before.autoFilter, edit)
    sheet.sortInfo = transformWorksheetSortState(before.sortInfo, range => transformSheetAxisRange(range, edit))
    // Original captions/absolute axes describe the unmodified source XML.
    delete sheet.legacySortHint
    sheet.nativeEditableRanges = before.nativeEditableRanges?.flatMap(rule => {
      const ranges = rule.ranges.flatMap(range => transformSheetAxisRange(range, edit))
      return ranges.length ? [{ ...rule, ranges }] : []
    })
    sheet.rangeProtectionRules = before.rangeProtectionRules?.flatMap(rule => {
      const ranges = rule.ranges.flatMap(range => transformSheetAxisRange(range, edit))
      return ranges.length ? [{ ...rule, ranges }] : []
    })
    sheet.outline = transformSheetOutlineForAxisEdit(before.outline, edit, before, sheet)
    const insertion = sheetAxisInsertionEdit(edit)
    if (insertion) {
      const freeze = readSheetFreeze(before), rows = edit.axis === SheetAxes.Row
      let first = (rows ? freeze.firstRow : freeze.firstColumn) ?? 0
      let end = first + (rows ? freeze.rows : freeze.columns)
      if (first < end && insertion.start < end) {
        if (insertion.kind === SheetAxisEditKinds.Insert) {
          if (insertion.start < first) first += insertion.count
          end += insertion.count
        } else {
          const after = (boundary: number) => boundary <= insertion.start ? boundary : Math.max(insertion.start, boundary - insertion.count)
          first = after(first); end = after(end)
        }
        setSheetFreeze(sheet, normalizeSheetFreeze(rows ? { ...freeze, rows: end - first, firstRow: first }
          : { ...freeze, columns: end - first, firstColumn: first }, sheet.rowCount ?? 1_048_576, sheet.columnCount ?? 16_384))
      }
    }
  }
  const tableNames = new Set((original.tables ?? []).map(table => table.name.toLowerCase()))
  const copiedTables = new Map<string, string>()
  let copiedNameScope: ReturnType<typeof indexFormulaDefinedNames> | undefined
  workbook.tables = original.tables?.flatMap(table => {
    if (table.sheetId !== target.id) return [structuredClone(table)]
    const tables = tableForEdit(table, edit)
    for (const duplicate of tables.slice(1)) {
      if (!copiedNameScope) {
        copiedNameScope = indexFormulaDefinedNames(original)
        for (const name of copiedNameScope.values()) tableNames.add(name.name.toLowerCase())
        for (const sheet of original.sheets) tableNames.add(sheet.name.toLowerCase())
      }
      copiedTables.set(duplicate.id, table.id)
      let sequence = 2, name = axisCopiedTableName(table.name, sequence)
      while (tableNames.has(name.toLowerCase())) { sequence++; name = axisCopiedTableName(table.name, sequence) }
      duplicate.name = name; tableNames.add(name.toLowerCase())
    }
    return tables
  })
  workbook.charts = original.charts?.flatMap(chart => {
    if ((chart.source.sheetId ?? chart.sheetId) !== target.id || chart.pivotTableId || chart.ownedPivot) return [structuredClone(chart)]
    const next = chartForEdit(chart, edit)
    return next ? [next] : []
  })
  const map = axisMapper(edit)
  const pivotTransform = {
    sheetId: target.id,
    range: (range: CellRange) => singleResourceRange(range, edit, '透视数据源'),
    outputRange: (range: CellRange) => singleResourceRange(range, edit, '透视输出'),
    point: (row: number, col: number) => {
      const index = map(edit.axis === SheetAxes.Row ? row : col)
      return index === undefined ? undefined : edit.axis === SheetAxes.Row ? { row: index, col } : { row, col: index }
    },
    sourceDirty: (range: CellRange) => {
      const interval = sheetRangeAxisInterval(range, edit.axis)
      if (edit.kind !== SheetAxisEditKinds.Move) return interval.end >= (edit.kind === SheetAxisEditKinds.Copy ? edit.destination : edit.start)
      if (edit.destination === edit.start || edit.destination === edit.start + edit.count) return false
      const start = Math.min(edit.start, edit.destination), end = Math.max(edit.start + edit.count - 1, edit.destination - 1)
      return interval.start <= end && interval.end >= start
    },
    ...(edit.axis === SheetAxes.Column ? { column: map } : {}),
  }
  transformWorkbookPivotSourceReports(original, workbook, pivotTransform)
  const removedTableIds = new Set((original.tables ?? []).filter(table => !workbook.tables?.some(next => next.id === table.id)).map(table => table.id))
  workbook.slicers = original.slicers?.flatMap(slicer => {
    if (slicer.tableId && removedTableIds.has(slicer.tableId)) return []
    const next = structuredClone(slicer)
    if (slicer.hostSheetId === target.id && slicer.drawing?.anchorType !== 'none') {
      const position = map(edit.axis === SheetAxes.Row ? slicer.position.row : slicer.position.column)
      if (position !== undefined) { if (edit.axis === SheetAxes.Row) next.position.row = position; else next.position.column = position }
      else { if (edit.axis === SheetAxes.Row) next.position.row = edit.start; else next.position.column = edit.start }
      if (next.drawing && next.drawing.anchorType !== 'none') {
        for (const point of [next.drawing.from, ...(next.drawing.anchorType === 'both' ? [next.drawing.to] : [])]) {
          const index = map(edit.axis === SheetAxes.Row ? point.row : point.column) ?? edit.start
          if (edit.axis === SheetAxes.Row) point.row = index; else point.column = index
        }
      }
    }
    if (JSON.stringify(next) !== JSON.stringify(slicer)) next.revision++
    return [next]
  })
  rewriteWorkbookFormulaDefinedNames(workbook, (formula, owner) => referenceFormula(formula, owner, target.name, edit))
  const before = original.sheets.find(sheet => sheet.id === target.id)!, after = workbook.sheets.find(sheet => sheet.id === target.id)!
  if (before.images) after.images = transformSheetImagesForAxisEdit(before.images, edit, after,
    { before: sheetClipboardObjectAxes(original, before), after: sheetClipboardObjectAxes(workbook, after) })
  reconcileSlicerConnectionResources(original, workbook, pivotTransform)
  refreshPivotSourceWorksheetOutputs(original, workbook)
  synchronizeLinkedPivotChartReports(original, workbook)
  for (const sheet of workbook.sheets) for (const cell of sheetTableTotalsSourceCells(workbook, sheet.id)) {
    if (cell.formula) rewriteFormulaImportCell(cell, referenceFormula(cell.formula, sheet.name, target.name, edit))
    if (cell.sparkline) cell.sparkline = mapSparklineReferences(cell.sparkline, text => referenceFormula(text, sheet.name, target.name, edit))
    if (cell.hyperlink) cell.hyperlink = internalHyperlink(cell.hyperlink, original, target.id, edit)
    if (cell.richText) cell.richText = cell.richText.map(run => typeof run.hyperlink === 'string'
      ? { ...run, hyperlink: internalHyperlink(run.hyperlink, original, target.id, edit) } : run)
  }
  for (const table of workbook.tables ?? []) {
    const owner = workbook.sheets.find(sheet => sheet.id === table.sheetId)?.name
    for (const column of table.columns) for (const key of ['formula', 'totalsRowFormula'] as const) {
      const formula = column[key]; if (typeof formula === 'string') column[key] = referenceFormula(formula, owner, target.name, edit)
    }
  }
  if (edit.kind === SheetAxisEditKinds.Delete) {
    const retained = new Map(workbook.tables?.map(table => [table.id, table]))
    for (const table of original.tables ?? []) {
      if (table.sheetId !== target.id) continue
      const current = retained.get(table.id)
      if (!current || current.columns.length !== table.columns.length) {
        rewriteWorkbookTableReferences(workbook, original, table.id, current?.range ?? null)
      }
    }
  }
  if (copiedTables.size) copyAxisTableFormulaResources(workbook, original, copiedTables, copiedNameScope!)
  reconcileSheetTableTotalsRowSources(workbook, original, copiedTables)
}
