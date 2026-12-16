// Deferred contracts: no tests, types, build, browser or WASM execute in this batch.
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankSheet, createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { createPivotTable, refreshPivotTable, setPivotField, setPivotOptions, setPivotCellCollapse,
  setPivotValuesPosition } from '../src/features/pivot/services/pivot-engine.ts'
import { pivotTableCellCollapseTarget, pivotTableFilterAtCell, pivotTableFilterCells,
  pivotTableFilterCellAvailable, pivotTableReportLayout } from '../src/features/pivot/services/pivot-table-report-layout.ts'
import { sheetPivotTableCanvasControls } from '../src/features/pivot/services/sheet-pivot-table-canvas-controls.ts'
import { createSpreadsheetCellPaint } from '../src/rendering/spreadsheet/scene.ts'
import { cellAddress, SpreadsheetGeometry } from '../src/rendering/spreadsheet/layout.ts'
import { toExcelWorkbookView } from '../src/services/excelViewAdapter.ts'
import { prepareSheetViewFormulaModels } from '../src/features/sheet-workbench/sheet-view-formulas.ts'
import { capturePivotTablePanelOwner } from '../src/features/pivot/services/pivot-table-panel-host.ts'
import { preparePivotTablePanelDependencies } from '../src/features/pivot/services/pivot-table-panel-dependencies.ts'

function fixture({ page = false, multiple = false, compact = false, records } = {}) {
  const workbook = createBlankWorkbook(), source = workbook.sheets[0], host = createBlankSheet('Report')
  workbook.id = 'canvas-pivot-unit'; source.id = 'data'; source.name = 'Data'; host.id = 'report'
  workbook.sheets.push(host); workbook.activeSheetId = host.id
  for (const sheet of workbook.sheets) {
    sheet.rowCount = 80; sheet.columnCount = 20; sheet.defaultRowHeight = 20; sheet.defaultColumnWidth = 80
  }
  const rows = [['Region', 'Item', 'Year', 'Quarter', 'Amount', 'Page'], ...(records ?? [
    ['North', 'A', 2024, 'Q1', 10, 'P'], ['North', 'B', 2024, 'Q2', 20, 'P'], ['South', 'C', 2025, 'Q1', 30, 'Q'],
  ])]
  rows.forEach((row, r) => row.forEach((value, c) => { source.cells[`${r}:${c}`] = createCell(r, c, value) }))
  const report = createPivotTable(workbook, { unitId: workbook.id, subUnitId: source.id, sheetName: source.name,
    range: { startRow: 0, endRow: rows.length - 1, startColumn: 0, endColumn: 5 } },
  { unitId: workbook.id, subUnitId: host.id, row: 8, col: 1 }, 'canvas-pivot')
  for (const [column, area] of [[0, 'row'], [1, 'row'], [2, 'column'], [3, 'column'], [4, 'value']])
    setPivotField(workbook, report, column, area, undefined, 'deferred')
  if (page) setPivotField(workbook, report, 5, 'filter', undefined, 'deferred')
  if (multiple) setPivotField(workbook, report, 4, 'value', undefined, 'deferred', null)
  setPivotOptions(workbook, report, { repeatRowLabels: false, showRowGrandTotal: false, showColGrandTotal: false,
    showRowSubtotals: false, showColSubtotals: false, layout: compact ? 'compact' : 'tabular' }, 'deferred')
  refreshPivotTable(workbook, report)
  const geometry = () => new SpreadsheetGeometry(toExcelWorkbookView(workbook).sheets.find(sheet => sheet.id === host.id))
  const viewport = { width: 900, height: 720, scrollLeft: 0, scrollTop: 0, zoom: 1 }
  const controls = (direction = 'ltr', view = viewport, permission = () => ({ visible: true, disabled: false })) =>
    sheetPivotTableCanvasControls(geometry(), view, [report], { direction, canUse: permission })
  return { workbook, report, source, host, geometry, viewport, controls }
}
const values = f => Array.from({ length: f.report.outputRange.endRow - 8 + 1 }, (_, row) =>
  Array.from({ length: f.report.outputRange.endCol }, (_, col) => f.host.cells[`${row + 8}:${col + 1}`]?.value ?? null))

test('field names precede members and a single measure preserves preference without a Values axis', () => {
  const f = fixture(), original = values(f), first = f.report.axisOutput.columnAxis[0].index
  assert.equal(f.report.axisOutput.headerRows, 3)
  assert.deepEqual(original[0].slice(2, 4), ['Year', 'Quarter'])
  assert.equal(original[1][first], 2024); assert.equal(original[2][first], 'Q1')
  assert.deepEqual(original[2].slice(0, 2), ['Region', 'Item'])
  setPivotValuesPosition(f.workbook, f.report, 'row', 0)
  assert.deepEqual(values(f), original)
  assert.equal(f.report.options.valuePosition, 'row'); assert.equal(f.report.options.valueIndex, 0)
  assert.equal(values(f).flat().includes('Values'), false)
})

test('multiple values insert the special gap after the title row on either axis', () => {
  const f = fixture({ multiple: true })
  setPivotValuesPosition(f.workbook, f.report, 'column', 1)
  let layout = pivotTableReportLayout(f.report), matrix = values(f), first = f.report.axisOutput.columnAxis[0].index
  assert.equal(layout.headerRows, 4); assert.equal(layout.columnMemberRow(0), 1); assert.equal(layout.columnMemberRow(1), 3)
  assert.equal(matrix[2][first], 'Amount'); assert.deepEqual(matrix[0].slice(2, 5), ['Year', 'Values', 'Quarter'])
  setPivotValuesPosition(f.workbook, f.report, 'row', 1)
  layout = pivotTableReportLayout(f.report); matrix = values(f)
  assert.equal(layout.headerRows, 3); assert.equal(layout.rowHeaderCount, 3)
  assert.deepEqual(matrix[2].slice(0, 3), ['Region', 'Values', 'Item'])
})

test('page filters use their value cell and shift collapse members and headings together', () => {
  const f = fixture({ page: true }), layout = pivotTableReportLayout(f.report), cells = pivotTableFilterCells(f.report)
  const page = cells.find(cell => cell.field.area === 'filter'), column = cells.find(cell => cell.field.area === 'column')
  assert.equal(layout.headerRows, 5); assert.equal(page.row, 8); assert.equal(page.col, 2)
  assert.equal(pivotTableFilterAtCell(f.report, 8, 1), undefined)
  assert.equal(column.row, 10)
  const row = f.report.axisOutput.rowAxis[0], col = f.report.axisOutput.columnAxis[0]
  assert.equal(pivotTableCellCollapseTarget(f.report, 8 + row.index, 1).field.name, 'Region')
  assert.equal(pivotTableCellCollapseTarget(f.report, 11, 1 + col.index).field.name, 'Year')
  const source = JSON.stringify(f.source.cells)
  setPivotCellCollapse(f.workbook, f.report, 11, 1 + col.index, true)
  assert.equal(f.report.collapseInfo[column.field.id]['2024'], true)
  assert.equal(JSON.stringify(f.source.cells), source)
})

test('compact headings expose only the first field while values-only columns retain their caption corner', () => {
  const f = fixture({ compact: true }), matrix = values(f)
  assert.equal(matrix[0][1], 'Column Labels'); assert.equal(matrix[2][0], 'Row Labels')
  assert.deepEqual(pivotTableFilterCells(f.report).map(cell => cell.field.name), ['Region', 'Year'])
  const noRows = fixture()
  for (const field of noRows.report.fields.filter(field => field.area === 'row')) field.area = 'hidden'
  refreshPivotTable(noRows.workbook, noRows.report)
  assert.equal(pivotTableReportLayout(noRows.report).rowHeaderCount, 1)
  assert.equal(values(noRows)[0][0], 'Amount'); assert.equal(noRows.report.axisOutput.columnAxis[0].index, 1)
})

for (const direction of ['ltr', 'rtl']) for (const zoom of [.5, 1, 2]) test(`${direction}/${zoom} projects button corners and clipping through frozen panes`, () => {
  const f = fixture({ page: true }); f.host.freeze = { rows: 12, columns: 2 }
  const view = { ...f.viewport, width: 720, height: 680, zoom, scrollLeft: 26.5, scrollTop: 13.25 }, before = JSON.stringify(f.workbook)
  const controls = f.controls(direction, view), geometry = f.geometry()
  assert.ok(controls.some(control => control.kind === 'filter')); assert.ok(controls.some(control => control.kind === 'collapse'))
  for (const control of controls) {
    const cell = geometry.cellRect(control.row, control.col, view, false)
    const right = control.kind === 'filter' ? direction === 'ltr' : direction === 'rtl'
    assert.equal(control.rect.width, 16 * zoom); assert.equal(control.rect.height, 16 * zoom)
    assert.equal(control.rect.x, right ? cell.x + cell.width - 17 * zoom : cell.x + zoom)
    assert.equal(control.rect.y, control.kind === 'filter' ? cell.y + cell.height - 17 * zoom : cell.y + zoom)
    assert.match(control.clipPath, /^inset\(/)
  }
  assert.equal(JSON.stringify(f.workbook), before)
})

test('permission denial hides controls, locks disable them, tiny cells clip or omit them and stale headings do not become members', () => {
  const f = fixture(), first = f.controls().find(control => control.kind === 'filter')
  assert.deepEqual(f.controls('ltr', f.viewport, () => ({ visible: false, disabled: false })), [])
  assert.ok(f.controls('ltr', f.viewport, () => ({ visible: true, disabled: true })).every(control => control.disabled))
  f.host.defaultRowHeight = 7
  assert.deepEqual(f.controls(), [])
  f.host.defaultRowHeight = 8
  assert.ok(f.controls().some(control => control.clipPath !== 'inset(0px 0px 0px 0px)'))
  f.host.defaultRowHeight = 20
  const cell = f.host.cells[`${first.row}:${first.col}`], saved = cell.metadata
  assert.equal(pivotTableFilterCellAvailable(pivotTableFilterAtCell(f.report, first.row, first.col), saved, 'foreign'), false)
  delete cell.metadata.pivotFilter; delete cell.metadata.pivotFieldId
  assert.equal(f.controls().some(control => control.key === first.key), false)
  assert.equal(f.controls().some(control => control.kind === 'collapse'), false)
})

test('collapse controls represent ancestors and omit repeated blank labels while retaining the first null member', () => {
  const f = fixture({ records: [[null, 'A', 2024, 'Q1', 10, 'P'], [null, 'B', 2024, 'Q2', 20, 'P'],
    ['South', 'C', 2025, 'Q1', 30, 'Q']] })
  const controls = f.controls().filter(control => control.kind === 'collapse')
  assert.ok(controls.some(control => control.tableFieldId === f.report.fields.find(field => field.name === 'Region').id))
  assert.equal(controls.some(control => ['Item', 'Quarter'].includes(control.label)), false)
  assert.equal(controls.filter(control => control.label === 'Region').length, 2)
  const year = controls.find(control => control.label === 'Year')
  setPivotCellCollapse(f.workbook, f.report, year.row, year.col, true)
  assert.equal(f.controls().find(control => control.kind === 'collapse' && control.label === 'Year' && control.col === year.col).collapsed, true)
})

for (const side of ['left', 'right']) test(`${side} editor inset constrains actual text and hit clips without altering detached output`, () => {
  const sheet = createBlankSheet(), view = toExcelWorkbookView({ ...createBlankWorkbook(), sheets: [sheet] }).sheets[0]
  view.rowCount = 4; view.columnCount = 4; view.defaultColumnWidth = 80; view.defaultRowHeight = 24
  view.cells.A1 = { value: 'A long report heading', rawValue: 'A long report heading', align: side }
  const geometry = new SpreadsheetGeometry(view), viewport = { width: 450, height: 160, zoom: 1.5, scrollLeft: 0, scrollTop: 0 }
  const detached = createSpreadsheetCellPaint(geometry, viewport, {})
  const controlled = createSpreadsheetCellPaint(geometry, viewport, { cellControlInsets: (row, col) => row === 0 && col === 0
    ? { left: side === 'left' ? 16 : 0, right: side === 'right' ? 16 : 0 } : undefined })
  const paints = result => result.background.commands.filter(command => command.kind === 'text' && command.text === view.cells.A1.value)
  const ordinary = paints(detached)[0], control = paints(controlled)[0], rect = geometry.cellRect(0, 0, viewport, false)
  assert.ok(ordinary); assert.ok(control)
  if (side === 'left') assert.ok(control.clip.x >= rect.x + 16 * viewport.zoom)
  else assert.ok(control.clip.x + control.clip.width <= rect.x + rect.width - 16 * viewport.zoom)
  assert.notDeepEqual(control.clip, ordinary.clip)
  assert.equal(view.cells[cellAddress(0, 0)].value, 'A long report heading')
})

test('the standalone Canvas collapse command publishes one parent history and supports undo and redo', async t => {
  const f = fixture(), undo = [], redo = []
  // Start with the standalone adapter's canonical data types and cached values.
  let view = toExcelWorkbookView(prepareSheetViewFormulaModels(toExcelWorkbookView(f.workbook), undefined, 'en-US').workbook), revision = 0
  const initial = structuredClone(view), compute = { memoryBudgetBytes: 128 * 1024 * 1024,
    submit() { throw new Error('This small report uses the bounded canonical planner') } }
  const standalone = {
    read: () => ({ view, unitId: f.workbook.id, sheetId: f.host.id, userId: 'owner', region: 'en-US', revision,
      navigationKey: 'same-selection', active: true }),
    prepare: (candidate, before, task) => preparePivotTablePanelDependencies(candidate, before, compute, {
      documentId: f.workbook.id, modelRevision: task.baseRevision ?? revision, userId: 'owner', signal: task.signal,
      assertCurrent: task.assertCurrent, remainingTimeoutMs: task.remainingTimeoutMs, recalculate: async value => value }),
    publish: (candidate, owner) => {
      if (!owner.current()) return false
      const next = toExcelWorkbookView(candidate); owner.accept(next)
      undo.push({ before: structuredClone(view), after: structuredClone(next) }); redo.length = 0
      view = next; revision++; return owner.sameTarget()
    },
    history: () => ({ canUndo: undo.length > 0, canRedo: redo.length > 0 }),
    navigateHistory: async direction => {
      const entry = (direction === 'undo' ? undo : redo).pop()
      if (entry) { (direction === 'undo' ? redo : undo).push(entry); view = structuredClone(direction === 'undo' ? entry.before : entry.after); revision++ }
    },
  }
  const capture = () => capturePivotTablePanelOwner({ studio: () => undefined, workbookId: () => view.id, sheetId: () => f.host.id,
    active: () => true, standalone: () => standalone })
  const owner = capture(); t.onTestFinished(() => owner.revoke())
  const row = f.report.anchor.row + f.report.axisOutput.rowAxis[0].index
  assert.equal(await owner.execute({ id: 'sheet.command.set-pivot-cell-collapse', input: { ...owner.context(), unitId: owner.unitId,
    hostSheetId: owner.sheetId, pivotTableId: f.report.id, row, col: f.report.anchor.col, collapse: true } }), true)
  const saved = structuredClone(view)
  assert.equal(undo.length, 1); assert.equal(owner.current(), false); assert.equal(owner.current(true), true)
  assert.ok(view.pivotTables[0].axisOutput.rowAxis.some(item => item.kind === 'collapsed'))
  assert.deepEqual(view.sheets[0].cells, initial.sheets[0].cells)
  const undoOwner = capture(); t.onTestFinished(() => undoOwner.revoke()); await undoOwner.navigateHistory('undo')
  assert.deepEqual(view, initial)
  const redoOwner = capture(); t.onTestFinished(() => redoOwner.revoke()); await redoOwner.navigateHistory('redo')
  assert.deepEqual(view, saved)
})
