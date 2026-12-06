import { createBlankWorkbook, type CellRange, type SpreadsheetSheet, type WorkbookModel } from '../../domain/model.ts'
import { readFormulaDefinedNames } from '../formula/formula-defined-names.ts'
import { readFormulaSpillOwner } from '../formula/formula-spill.ts'
import { DetachedWorksheetDependencyError, importWorksheetDependencies, type WorksheetDependencyScope } from '../charts/chart-source-import.ts'
import { chartSourceFixedArrayIntersections, indexChartSourceFixedArrays, type ChartSourceFixedArrays } from '../charts/chart-source-array-dependencies.ts'
import { assertSheetCommandRanges, sheetRangesEqual } from './sheet-range-command.ts'
import { assertSheetClipboardWorkbookResources } from './sheet-clipboard-resource-validation.ts'
import { clipboardDependencyKey, crossCutDateRanges, type ClipboardDependencySource } from './sheet-clipboard-cross-dependencies.ts'
import type { ClipboardSlicerTableMapping } from './sheet-clipboard-slicer-tables.ts'
import type { SheetClipboardSnapshot } from './sheet-clipboard-types.ts'

type DependencyModel = Pick<WorkbookModel, 'id' | 'date1904' | 'sheets' | 'tables' | 'pivotTables' | 'pivotCaches' | 'styles' | 'rangeThemes'>
type ObjectFormulaRoot = WorksheetDependencyScope & { backingSheetId: string }
export interface SheetClipboardObjectFormulas {
  version: 1
  model: DependencyModel
  cellCount: number
  roots: ObjectFormulaRoot[]
  /** Scope receipt from the actual source for the copy command's last permission check. */
  reads: WorksheetDependencyScope[]
  /** Includes sheets whose names or empty references were read without cells. */
  readSheets?: string[]
  dates: WorksheetDependencyScope[]
  tables: [sourceId: string, backingId: string][]
}

const MAX_SHEETS = 512, MAX_CELLS = 250_000, MAX_SCOPES = 8192
const record = (value: unknown): value is Record<string, unknown> => !!value && typeof value === 'object' && !Array.isArray(value)
const identifier = (value: unknown): value is string => typeof value === 'string' && value.length > 0 && value.length <= 4096
const dimension = (value: number | undefined, max: number) => value === undefined || Number.isInteger(value) && value >= 1 && value <= max

export function* captureClipboardObjectFormulas(workbook: WorkbookModel, snapshot: SheetClipboardSnapshot, userId: string):
  Generator<number, SheetClipboardObjectFormulas | undefined> {
  const roots = snapshot.objectData
  if (!roots?.length) return undefined
  const sheets = new Map(workbook.sheets.map(sheet => [sheet.id, sheet]))
  const fixedArrays = new Map<string, ChartSourceFixedArrays>()
  let hasFormula = false, processed = 0
  for (const { sheetId, range } of roots) {
    const sheet = sheets.get(sheetId)!
    for (let row = range.startRow; row <= range.endRow && !hasFormula; row++) {
      for (let col = range.startCol; col <= range.endCol; col++) {
        const cell = sheet.cells[`${row}:${col}`]
        if (cell?.formula || readFormulaSpillOwner(cell)) { hasFormula = true; break }
        if (++processed % 512 === 0) yield 0
      }
    }
    if (!hasFormula) {
      let arrays = fixedArrays.get(sheetId)
      if (!arrays) {
        const indexer = indexChartSourceFixedArrays(sheet)
        try {
          for (;;) {
            const step = indexer.next()
            if (step.done) { arrays = step.value; fixedArrays.set(sheetId, arrays); break }
            yield 0
          }
        } finally { indexer.return?.(undefined as never) }
      }
      hasFormula = !chartSourceFixedArrayIntersections(arrays, range).next().done
    }
    if (hasFormula) break
  }
  if (!hasFormula) return undefined
  const backing = createBlankWorkbook()
  backing.id = `clipboard-dependencies-${crypto.randomUUID()}`
  backing.date1904 = workbook.date1904
  const dateRanges = crossCutDateRanges(workbook)
  const importer = importWorksheetDependencies(workbook, backing, { roots, dateRanges },
    { userId, targetSheetId: backing.activeSheetId })
  try {
    for (;;) {
      const step = importer.next()
      if (!step.done) { yield 0; continue }
      const plan = step.value
      if (plan.sheets.length > MAX_SHEETS || plan.copiedCells > MAX_CELLS || roots.some(scope => !plan.sheetIds.has(scope.sheetId))) return undefined
      const dates = [...dateRanges].flatMap(([sheetId, ranges]) => {
        const backingSheet = plan.sheetIds.get(sheetId)
        return backingSheet ? ranges.map(range => ({ sheetId: backingSheet, range: { ...range } })) : []
      }).filter(({ range }) => range.startRow <= range.endRow && range.startCol <= range.endCol)
      if (dates.length > MAX_SCOPES) return undefined
      return { version: 1, cellCount: plan.sheets.reduce((count, sheet) => count + Object.keys(sheet.cells).length, 0),
        model: { id: backing.id, date1904: backing.date1904, sheets: plan.sheets,
        tables: plan.tables, pivotTables: plan.pivotTables, pivotCaches: plan.pivotCaches, styles: plan.styles, rangeThemes: plan.rangeThemes },
        roots: roots.map(({ sheetId, range }) => ({ sheetId, range: { ...range }, backingSheetId: plan.sheetIds.get(sheetId)! })),
        reads: plan.sourceRanges.map(({ sheetId, range }) => ({ sheetId, range: { ...range } })),
        readSheets: [...plan.sourceSheetIds],
        dates,
        tables: (snapshot.slicerTables?.tables ?? []).flatMap(table => {
          const backingId = plan.tableIds.get(table.id)
          return backingId ? [[table.id, backingId]] : []
        }),
      }
    }
  } catch (error) {
    // Copy the viewable cache when a transitive source cannot be copied under
    // the same permission or range budget. The cache already passed root ACLs.
    if (error instanceof DetachedWorksheetDependencyError || error instanceof RangeError) return undefined
    throw error
  } finally { importer.return?.(undefined as never) }
}

export function assertClipboardObjectFormulas(snapshot: SheetClipboardSnapshot): void {
  const graph = snapshot.objectFormulas
  if (graph === undefined) return
  const invalid = () => new TypeError('剪贴板对象公式依赖无效。')
  if (!record(graph) || graph.version !== 1 || !snapshot.objectData
    || !Number.isSafeInteger(graph.cellCount) || graph.cellCount < 1 || graph.cellCount > MAX_CELLS
    || !record(graph.model) || !identifier(graph.model.id) || typeof graph.model.date1904 !== 'boolean'
    || !Array.isArray(graph.model.sheets) || !graph.model.sheets.length || graph.model.sheets.length > MAX_SHEETS
    || graph.model.date1904 !== snapshot.source?.date1904 || graph.model.id === snapshot.source?.unitId
    || !Array.isArray(graph.roots) || graph.roots.length !== snapshot.objectData.length
    || !Array.isArray(graph.reads) || graph.reads.length > MAX_SCOPES
    || graph.readSheets !== undefined && (!Array.isArray(graph.readSheets) || graph.readSheets.length > MAX_SHEETS
      || graph.readSheets.some(sheetId => !identifier(sheetId)) || new Set(graph.readSheets).size !== graph.readSheets.length)
    || !Array.isArray(graph.dates) || graph.dates.length > MAX_SCOPES || !Array.isArray(graph.tables)) throw invalid()
  const ids = new Set<string>(), names = new Set<string>()
  let count = 0
  for (const sheet of graph.model.sheets) {
    if (!record(sheet) || !identifier(sheet.id) || !identifier(sheet.name) || ids.has(sheet.id) || names.has(sheet.name.toLowerCase())
      || sheet.visible !== false || !record(sheet.cells) || !Array.isArray(sheet.mergedRanges) || sheet.mergedRanges.length > MAX_SCOPES
      || !dimension(sheet.rowCount, 1_048_576) || !dimension(sheet.columnCount, 16_384)
      || sheet.images || sheet.shapes || sheet.cellNotes || sheet.cellThreads || sheet.nativeProtection || sheet.worksheetProtection
      || sheet.rangeProtectionRules || sheet.backgroundImage || sheet.dataValidations || sheet.conditionalFormats) throw invalid()
    ids.add(sheet.id); names.add(sheet.name.toLowerCase())
    assertSheetCommandRanges(sheet.mergedRanges)
    for (const [key, cell] of Object.entries(sheet.cells)) {
      if (++count > MAX_CELLS || !record(cell) || !Number.isSafeInteger(cell.row) || !Number.isSafeInteger(cell.col)
        || cell.row < 0 || cell.row >= (sheet.rowCount ?? 1_048_576) || cell.row >= 1_048_576
        || cell.col < 0 || cell.col >= (sheet.columnCount ?? 16_384) || cell.col >= 16_384
        || key !== `${cell.row}:${cell.col}` || cell.id !== key || !record(cell.style) || !record(cell.style.font)
        || typeof cell.style.numberFormat !== 'string' || typeof cell.display !== 'string'
        || cell.formula !== null && (typeof cell.formula !== 'string' || cell.formula.length > 32_768)
        || cell.value !== null && !['string', 'number', 'boolean'].includes(typeof cell.value)
        || typeof cell.value === 'number' && !Number.isFinite(cell.value)) throw invalid()
    }
  }
  for (const [index, scope] of graph.roots.entries()) {
    const original = snapshot.objectData[index]!
    if (!scope || scope.sheetId !== original.sheetId || !ids.has(scope.backingSheetId) || !scope.range || !sheetRangesEqual(scope.range, original.range)) throw invalid()
  }
  if (graph.readSheets && (graph.roots.some(scope => !graph.readSheets!.includes(scope.sheetId))
    || graph.reads.some(scope => !graph.readSheets!.includes(scope?.sheetId)))) throw invalid()
  if (count !== graph.cellCount) throw invalid()
  for (const scope of graph.reads) {
    if (!scope || !identifier(scope.sheetId) || !scope.range) throw invalid()
    assertSheetCommandRanges([scope.range])
  }
  for (const scope of graph.dates) {
    if (!scope || !ids.has(scope.sheetId) || !scope.range) throw invalid()
    assertSheetCommandRanges([scope.range])
  }
  if (Object.keys(graph.model).some(key => !['id', 'date1904', 'sheets', 'tables', 'pivotTables', 'pivotCaches', 'styles', 'rangeThemes'].includes(key))) throw invalid()
  assertSheetClipboardWorkbookResources(graph.model)
  if (graph.model.tables?.some(table => !ids.has(table.sheetId)) || graph.model.pivotTables?.some(report =>
    report.source.unitId !== graph.model.id || report.anchor.unitId !== graph.model.id
      || !ids.has(report.source.subUnitId) || !ids.has(report.anchor.subUnitId))
    || graph.model.pivotCaches?.some(cache => cache.source.unitId !== graph.model.id || !ids.has(cache.source.subUnitId))) throw invalid()
  const tables = new Map(graph.model.tables?.map(table => [table.id, table]))
  const slicerTables = new Map(snapshot.slicerTables?.tables.map(table => [table.id, table]))
  const matched = new Set<string>()
  for (const pair of graph.tables) {
    if (!Array.isArray(pair) || pair.length !== 2 || matched.has(pair[0])) throw invalid()
    const from = slicerTables.get(pair[0]), to = tables.get(pair[1])
    if (!from || !to || !sheetRangesEqual(from.range, to.range) || from.columns.length !== to.columns.length
      || !graph.roots.some(root => root.sheetId === from.sheetId && root.backingSheetId === to.sheetId)
      || from.columns.some((column, index) => column.name !== to.columns[index]?.name)) throw invalid()
    matched.add(pair[0])
  }
}

export function clipboardFormulaSourceCapacity(snapshot: SheetClipboardSnapshot): { sheets: number; cells: number } {
  const graph = snapshot.objectFormulas
  if (!graph) return { sheets: snapshot.objectData?.length ?? 0,
    cells: (snapshot.objectData ?? []).reduce((count, data) => count + data.cells.length, 0) }
  return { sheets: graph.model.sheets.length, cells: graph.cellCount }
}

export function* pasteClipboardObjectFormulas(workbook: WorkbookModel, snapshot: SheetClipboardSnapshot, userId: string):
  Generator<number, { sheets: SpreadsheetSheet[]; bindings: Map<string, ClipboardDependencySource>; tables: ClipboardSlicerTableMapping }> {
  const graph = snapshot.objectFormulas!
  const source: WorkbookModel = { ...graph.model, id: graph.model.id, kind: 'workbook', name: 'Clipboard dependencies',
    activeSheetId: graph.model.sheets[0]!.id, modified: false }
  const roots = graph.roots.map(({ backingSheetId, range }) => ({ sheetId: backingSheetId, range }))
  const dates = new Map<string, CellRange[]>()
  for (const { sheetId, range } of graph.dates) {
    const ranges = dates.get(sheetId) ?? []
    ranges.push(range); dates.set(sheetId, ranges)
  }
  const importer = importWorksheetDependencies(source, workbook, { roots, dateRanges: dates }, { userId, targetSheetId: workbook.activeSheetId })
  try {
    for (;;) {
      const step = importer.next()
      if (!step.done) { yield 0; continue }
      const plan = step.value, bindings = new Map<string, ClipboardDependencySource>()
      for (const { sheetId, range, backingSheetId } of graph.roots) {
        const destinationId = plan.sheetIds.get(backingSheetId)
        if (!destinationId) throw new Error('粘贴对象的公式依赖缺少数据工作表。')
        bindings.set(clipboardDependencyKey(sheetId, range), { sheetId: destinationId, range: { ...range } })
      }
      const tableIds: ClipboardSlicerTableMapping = new Map()
      const targetTables = new Map(plan.tables.map(table => [table.id, table]))
      for (const [sourceId, backingId] of graph.tables) {
        const original = snapshot.slicerTables!.tables.find(table => table.id === sourceId)!
        const copied = targetTables.get(plan.tableIds.get(backingId) ?? '')
        if (!copied) throw new Error('粘贴切片器的公式依赖缺少结构化表。')
        tableIds.set(sourceId, { id: copied.id, columns: new Map(original.columns.map((column, index) => [column.id, copied.columns[index]!.id])) })
      }
      const indices = new Map([...workbook.sheets, ...plan.sheets].map((sheet, index) => [sheet.id, index]))
      for (const sheet of plan.sheets) {
        sheet.metadata = { ...sheet.metadata, hiddenState: 'veryHidden', officeClipboardObjectData: snapshot.id }
      }
      for (const name of readFormulaDefinedNames({ sheets: plan.sheets })) {
        if (typeof name.record.localSheetId === 'number' && name.owner) name.record.localSheetId = indices.get(name.owner)
      }
      // The workbook is a private paste candidate. Install the complete plan
      // before creating dependent chart, pivot or slicer resources.
      if (plan.tables.length) workbook.tables = [...workbook.tables ?? [], ...plan.tables]
      if (plan.pivotTables.length) workbook.pivotTables = [...workbook.pivotTables ?? [], ...plan.pivotTables]
      if (plan.pivotCaches.length) workbook.pivotCaches = [...workbook.pivotCaches ?? [], ...plan.pivotCaches]
      if (Object.keys(plan.styles).length) workbook.styles = { ...workbook.styles, ...plan.styles }
      if (Object.keys(plan.rangeThemes).length) workbook.rangeThemes = { ...workbook.rangeThemes, ...plan.rangeThemes }
      return { sheets: plan.sheets, bindings, tables: tableIds }
    }
  } finally { importer.return?.(undefined as never) }
}

