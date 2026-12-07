import assert from 'node:assert/strict'
import { afterAll, beforeAll, test } from 'vitest'
import { createServer } from 'vite'
import { SpreadsheetGeometry } from '../src/rendering/spreadsheet/layout.ts'
import { createSpreadsheetScene } from '../src/rendering/spreadsheet/scene.ts'
import { toExcelWorkbookView, applyExcelWorkbookView } from '../src/services/excelViewAdapter.ts'
import { createCellEditorLayout } from '../src/rendering/spreadsheet/editor-layout.ts'
import { sheetHeaderAxisIndexAt } from '../src/rendering/spreadsheet/header-drag.ts'
import { sheetDrawingPaneLayouts, sheetDrawingWorldPoint } from '../src/features/sheet-drawings/sheet-drawing-viewport.ts'

let server, runtime
beforeAll(async () => {
  server = await createServer({ server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' })
  runtime = await server.ssrLoadModule('/packages/office-studio/src/index.ts')
})
afterAll(async () => { await server?.close() })

test('worksheet gridline paint, visibility and history have the same worksheet-scoped authority', t => {
  const initial = runtime.createBlankWorkbook()
  initial.id = 'gridline-book'
  initial.sheets = ['Data', 'Peer'].map(name => ({ ...runtime.createBlankSheet(name), id: name, rowCount: 40, columnCount: 20 }))
  initial.activeSheetId = 'Data'
  const studio = new runtime.OfficeStudio({ workbook: initial })
  t.onTestFinished(() => studio.dispose())
  const api = runtime.FOffice.newAPI(studio), book = api.getActiveWorkbook(), [data, peer] = book.getSheets()
  const events = []
  api.addEvent(api.Event.CommandExecuted, event => events.push(event.id))
  assert.equal(peer.getGridLinesColor(), undefined)
  assert.equal(peer.setGridLinesColor('#123abc'), peer)
  assert.equal(data.getGridLinesColor(), undefined)
  assert.equal(peer.getGridLinesColor(), '#123abc')
  assert.deepEqual(events, ['sheet.command.set-gridlines-color'])
  const history = () => studio.editor.history.units[book.getId()].undo.length
  assert.equal(history(), 1)
  assert.equal(api.executeCommandSync('sheet.command.set-gridlines-color', { unitId: book.getId(), subUnitId: peer.getSheetId(), color: '#123abc' }), false)
  assert.equal(history(), 1)
  peer.setHiddenGridlines(true)
  assert.equal(peer.getHiddenGridlines(), true)
  assert.equal(peer.getGridLinesColor(), '#123abc')

  book.undo(); assert.equal(peer.getHiddenGridlines(), false)
  book.undo(); assert.equal(peer.getGridLinesColor(), undefined)
  book.redo(); assert.equal(peer.getGridLinesColor(), '#123abc')
  const saved = book.save(), reopened = api.createWorkbook({ ...saved, id: 'gridline-reopened' })
  assert.equal(reopened.getSheetBySheetId(peer.getSheetId()).getGridLinesColor(), '#123abc')
  peer.setGridLinesColor(null)
  assert.equal(peer.getGridLinesColor(), undefined)
  book.undo(); assert.equal(peer.getGridLinesColor(), '#123abc')
  const model = studio.getWorkbookModel(book.getId()), view = toExcelWorkbookView(model)
  const peerView = view.sheets.find(sheet => sheet.id === peer.getSheetId())
  assert.equal(peerView.gridlinesColor, '#123abc')
  peerView.gridlinesColor = null
  assert.equal(applyExcelWorkbookView(model, view).sheets.find(sheet => sheet.id === peer.getSheetId()).gridlinesColor, undefined)
})

test('both backends receive the worksheet color and snapped geometry through the shared scene', () => {
  const view = { id: 'gridline-sheet', name: 'Gridline', cells: {}, rowCount: 20, columnCount: 20, merges: [], gridlinesColor: '#123abc' }
  const viewport = { width: 301.25, height: 175.5, zoom: 1.17, scrollLeft: 13.5, scrollTop: 8.7 }
  const draw = patch => createSpreadsheetScene(new SpreadsheetGeometry({ ...view, ...patch }), viewport,
    { activeCell: '', selectedCells: [], canViewCell: (row, column) => row !== 2 || column !== 1 }).commands
  const colored = draw({}).filter(cmd => cmd.kind === 'rect' && cmd.stroke === '#123abc')
  assert.ok(colored.length > 1)
  assert.ok(colored.every(cmd => cmd.pixelSnap && cmd.strokeWidth === 1 && cmd.clip))
  assert.equal(draw({ showGridlines: false }).some(cmd => cmd.stroke === '#123abc'), false)
  assert.ok(draw({ gridlinesColor: null }).some(cmd => cmd.stroke === '#d5d7dc'))
})


test('nonzero pane origins are separate from split counts and commit through API and history', t => {
  const initial = runtime.createBlankWorkbook()
  initial.id = 'freeze-origin-book'
  initial.sheets[0].rowCount = 50; initial.sheets[0].columnCount = 30
  const studio = new runtime.OfficeStudio({ workbook: initial })
  t.onTestFinished(() => studio.dispose())
  const api = runtime.FOffice.newAPI(studio), book = api.getActiveWorkbook(), sheet = book.getActiveSheet()
  assert.equal(api.executeCommandSync('sheet.command.set-selection-frozen', { unitId: book.getId(),
    visibleStart: { row: 4, column: 3 }, primary: { row: 6, column: 5, rangeType: 0 } }), true)
  assert.deepEqual(sheet.getFreeze(), { startRow: 6, startColumn: 5, ySplit: 2, xSplit: 2 })
  assert.equal(sheet.getFrozenRows(), 6, 'fixed Univer reports the first scrolling index')
  assert.deepEqual(sheet.getFrozenRowRange(), { startRow: 4, endRow: 5 })
  assert.deepEqual(sheet.getFrozenColumnRange(), { startColumn: 3, endColumn: 4 })
  book.undo(); assert.deepEqual(sheet.getFreeze(), { startRow: -1, startColumn: -1, ySplit: 0, xSplit: 0 })
  book.redo(); assert.deepEqual(sheet.getFrozenRowRange(), { startRow: 4, endRow: 5 })
  const saved = book.save(), reopened = api.createWorkbook({ ...saved, id: 'freeze-origin-reopened' })
  assert.deepEqual(reopened.getActiveSheet().getFreeze(), sheet.getFreeze())
  sheet.setFrozenRows(8, 6)
  assert.deepEqual(sheet.getFreeze(), { startRow: 9, startColumn: 5, ySplit: 3, xSplit: 2 })
  sheet.cancelFreeze()
  assert.deepEqual(sheet.getFreeze(), { startRow: -1, startColumn: -1, ySplit: 0, xSplit: 0 })
})

test('permission denies both gridline and freeze mutations without publishing history', t => {
  const workbook = runtime.createBlankWorkbook()
  workbook.id = 'readonly-view-book'
  workbook.sheets[0].worksheetProtection = { id: 'locked', permissionId: 'locked', unitType: 'worksheet', ownerUserId: 'owner', allowedUserIds: [],
    editState: 'onlyMe', viewState: 'othersCanView' }
  const studio = new runtime.OfficeStudio({ workbook, currentUserId: 'viewer' })
  t.onTestFinished(() => studio.dispose())
  const book = runtime.FOffice.newAPI(studio).getActiveWorkbook(), sheet = book.getActiveSheet()
  assert.throws(() => sheet.setGridLinesColor('#123abc'))
  assert.throws(() => sheet.setFrozenRows(2))
  assert.equal(sheet.getGridLinesColor(), undefined)
  assert.equal(sheet.getFrozenRows(), 0)
  assert.equal(studio.editor.history.units[book.getId()]?.undo.length ?? 0, 0)
})

test('nonzero frozen pane transforms agree across hits, headers, editor and drawing handles', () => {
  const sheet = { id: 'freeze-origin-geometry', name: 'Frozen', cells: {}, rowCount: 30, columnCount: 20, merges: [],
    defaultRowHeight: 20, defaultColumnWidth: 60, freeze: { rows: 2, columns: 2, firstRow: 4, firstColumn: 3 } }
  const grid = new SpreadsheetGeometry(sheet)
  const view = { width: 500, height: 240, zoom: 1.25, scrollTop: 25, scrollLeft: 75 }
  const { headerWidth: x, headerHeight: y } = grid
  assert.deepEqual(grid.firstVisibleCell(view), { row: 4, column: 3 })
  assert.deepEqual(grid.cellRect(4, 3, view), { x, y, width: 75, height: 25 })
  assert.deepEqual(grid.hitTest(x + 2, y + 2, view), { kind: 'cell', row: 4, column: 3, key: 'D5' })
  assert.deepEqual(grid.hitTest(x + 152, y + 52, view), { kind: 'cell', row: 7, column: 6, key: 'G8' })
  assert.equal(sheetHeaderAxisIndexAt(grid, view, 'row', y + 52), 7)
  assert.equal(sheetHeaderAxisIndexAt(grid, view, 'column', x + 152), 6)
  assert.equal(createCellEditorLayout(grid, 'A1', view), undefined)
  assert.ok(createCellEditorLayout(grid, 'D5', view).clip.width > 0)
  const scene = createSpreadsheetScene(grid, view, { activeCell: 'D5', selectedCells: [], interactionTheme: { frozen: '#9eacbf' } })
  const guides = scene.commands.filter(command => command.kind === 'rect' && command.fill === '#9eacbf')
  assert.equal(guides.length, 2)
  assert.ok(guides.some(rect => rect.x + rect.width === x + 150 && rect.width === 2 && rect.height === view.height))
  assert.ok(guides.some(rect => rect.y + rect.height === y + 50 && rect.height === 2 && rect.width === view.width))
  const frame = { matrix: { a: 1, b: 0, c: 0, d: 1, e: 190, f: 85 }, width: 35, height: 12 }
  const pane = sheetDrawingPaneLayouts(grid, view, frame).find(p => p.frozenX && p.frozenY)
  assert.ok(pane)
  assert.deepEqual(sheetDrawingWorldPoint(view, pane.handles.nw, pane), { x: 190, y: 85 })
})
