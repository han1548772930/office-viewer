import assert from 'node:assert/strict'
import { afterAll, beforeAll, test } from 'vitest'
import { createServer } from 'vite'
import { parseViewZoomPercent } from '../src/domain/view-zoom.ts'
import { SHEET_ZOOM_COMMANDS, sheetWheelZoomRatio } from '../src/domain/sheet-zoom.ts'
import { SHEET_CROSSHAIR_OPERATIONS } from '../src/features/sheet-crosshair/crosshair-highlight.ts'
import { scanFormulaReferenceAreas } from '../src/features/formula/formula-reference-areas.ts'
import { sheetFormulaPickedAddress, sheetFormulaReferenceGuides, sheetFormulaReferenceSlot, sheetFunctionPickedReference, sheetFunctionReferenceSlot } from '../src/features/sheet-workbench/sheet-formula-reference-pick.ts'
import { buildSheetFunctionFormula, SHEET_FUNCTION_CATALOG } from '../src/features/sheet-workbench/sheet-function-catalog.ts'
import { joinSheetFunctionArguments, sheetFunctionArgumentSlots, splitSheetFunctionArguments } from '../src/features/sheet-workbench/sheet-function-arguments.ts'

let server, runtime
beforeAll(async () => {
  server = await createServer({ server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' })
  runtime = await server.ssrLoadModule('/packages/office-studio/src/index.ts')
})
afterAll(async () => { await server?.close() })

function createOffice(t) {
  const studio = new runtime.OfficeStudio()
  t.onTestFinished(() => studio.dispose())
  return { studio, api: runtime.FOffice.newAPI(studio) }
}

test('crosshair operations are instance-scoped across worksheets with no content history or saved preference', t => {
  const { api, studio } = createOffice(t), other = createOffice(t)
  const book = api.getActiveWorkbook(), sheet = book.getActiveSheet(), peer = book.insertSheet('Peer')
  book.setActiveSheet(sheet)
  const history = () => structuredClone(studio.editor.history.captureSavepoint(book.getId()))
  const before = history(), changes = []
  api.addEvent(api.Event.CrosshairHighlightEnabledChanged, event => changes.push([event.enabled, event.worksheet.getSheetId()]))
  assert.equal(api.setCrosshairHighlightEnabled(true), api)
  assert.equal(api.getCrosshairHighlightEnabled(), true)
  assert.equal(api.executeCommandSync(SHEET_CROSSHAIR_OPERATIONS.enable, undefined), false)
  assert.equal(other.api.getCrosshairHighlightEnabled(), false)
  book.setActiveSheet(peer)
  assert.equal(api.getCrosshairHighlightEnabled(), true)
  api.setCrosshairHighlightEnabled(false)
  assert.deepEqual(changes, [[true, sheet.getSheetId()], [false, peer.getSheetId()]])
  assert.equal(api.executeCommandSync(SHEET_CROSSHAIR_OPERATIONS.setColor, { value: 'highlight.background.16' }), true)
  assert.equal(studio.getSheetCrosshairState().enabled, true)
  assert.equal(studio.getSheetCrosshairState().token, 'highlight.background.16')
  assert.equal(api.executeCommandSync(SHEET_CROSSHAIR_OPERATIONS.setColor, { value: 'highlight.background.17' }), false)
  assert.deepEqual(history(), before)
  assert.ok(!JSON.stringify(book.getSnapshot()).includes('highlight.background.16'))
})

test('worksheet zoom targets inactive tabs, respects the editor guard, and roundtrips fractional scales without an edit', t => {
  const { api, studio } = createOffice(t)
  const book = api.getActiveWorkbook(), sheet = book.getActiveSheet(), peer = book.insertSheet('Peer')
  book.setActiveSheet(sheet)
  const unitId = book.getId(), before = studio.editor.history.captureSavepoint(unitId), revision = studio.getWorkbookRevision(unitId)
  assert.equal(peer.zoom(0.75), peer)
  assert.equal(book.getActiveSheet().getSheetId(), sheet.getSheetId())
  assert.equal(sheet.getZoom(), 1)
  assert.equal(peer.getZoom(), 0.75)
  const guard = studio.registerWorksheetZoomGuard(unitId, () => true)
  sheet.zoom(1.17)
  assert.equal(sheet.getZoom(), 1)
  guard.dispose()
  assert.equal(api.executeCommandSync(SHEET_ZOOM_COMMANDS.fromToolbar, { value: 117 }), true)
  assert.equal(api.executeCommandSync(SHEET_ZOOM_COMMANDS.change, { delta: 0.08 }), true)
  assert.equal(sheet.getZoom(), 1.25)
  assert.equal(api.executeCommandSync(SHEET_ZOOM_COMMANDS.operation, { unitId, subUnitId: 'missing', zoomRatio: 1.8 }), false)
  assert.equal(studio.getWorkbookRevision(unitId), revision)
  assert.deepEqual(studio.editor.history.captureSavepoint(unitId), before)
  const snapshot = book.getSnapshot(), sheetId = sheet.getSheetId(), peerId = peer.getSheetId()
  assert.equal(snapshot.sheets[sheetId].zoomRatio, 1.25)
  assert.equal(snapshot.sheets[peerId].zoomRatio, 0.75)
  const reopened = api.createWorkbook({ ...snapshot, id: 'zoom-public-reopened' })
  assert.equal(reopened.getSheetBySheetId(sheetId).getZoom(), 1.25)
  assert.equal(reopened.getSheetBySheetId(peerId).getZoom(), 0.75)
  const internal = api.createWorkbook({ ...book.save(), id: 'zoom-internal-reopened' })
  assert.equal(internal.getSheetBySheetId(peerId).getZoom(), 0.75)
  assert.equal(sheet.zoom(9).getZoom(), 4)
  assert.equal(peer.zoom(0.01).getZoom(), 0.1)
})

test('toolbar zoom dispatches to the addressed operation and respects nested veto and edit guards', t => {
  const { api, studio } = createOffice(t)
  const book = api.getActiveWorkbook(), sheet = book.getActiveSheet(), unitId = book.getId(), subUnitId = sheet.getSheetId()
  const seen = []
  let veto = true, blockOnOperation = false, editing = false
  const guard = studio.registerWorksheetZoomGuard(unitId, () => editing)
  const observer = studio.events.addEvent('BeforeCommandExecute', event => {
    if (!Object.values(SHEET_ZOOM_COMMANDS).includes(event.id)) return
    seen.push(event.id)
    if (event.id === SHEET_ZOOM_COMMANDS.operation) {
      if (veto) event.cancel = true
      if (blockOnOperation) editing = true
    }
  })
  try {
    const set = value => api.executeCommandSync(SHEET_ZOOM_COMMANDS.fromToolbar, { unitId, subUnitId, value })
    assert.equal(set(117), false)
    assert.deepEqual(seen, [SHEET_ZOOM_COMMANDS.fromToolbar, SHEET_ZOOM_COMMANDS.set, SHEET_ZOOM_COMMANDS.operation])
    assert.equal(sheet.getZoom(), 1)
    veto = false; blockOnOperation = true
    assert.equal(set(117), false)
    assert.equal(sheet.getZoom(), 1)
    blockOnOperation = false; editing = false
    assert.equal(set(0), true)
    assert.equal(sheet.getZoom(), 0.1)
  } finally { observer.dispose(); guard.dispose() }
})

test('implicit toolbar zoom cannot follow a sheet switch made by a command observer', t => {
  const { api, studio } = createOffice(t)
  const book = api.getActiveWorkbook(), first = book.getActiveSheet(), second = book.insertSheet('Second')
  book.setActiveSheet(first)
  const observer = studio.events.addEvent('BeforeCommandExecute', event => {
    if (event.id === SHEET_ZOOM_COMMANDS.fromToolbar) book.setActiveSheet(second)
  })
  try {
    assert.throws(() => api.executeCommandSync(SHEET_ZOOM_COMMANDS.fromToolbar, { value: 165 }), /目标工作表/)
    assert.equal(first.getZoom(), 1)
    assert.equal(second.getZoom(), 1)
  } finally { observer.dispose() }
})

test('zoom input parses a single optional percent sign, clamps and rejects invalid drafts', () => {
  for (const [text, value] of [[' 112.6 % ', 113], ['0', 10], ['401%', 400], [' 50 ', 50]]) assert.equal(parseViewZoomPercent(text), value)
  for (const text of ['', ' % ', '20%%', '20px', 'Infinity', 'NaN']) assert.equal(parseViewZoomPercent(text), undefined)
})

test('wheel zoom handles trackpad and wheel deltas, soft steps and bounds', () => {
  assert.equal(sheetWheelZoomRatio(1, { deltaX: 0, deltaY: -120, deltaMode: 0 }), 1.14)
  assert.equal(sheetWheelZoomRatio(0.9, { deltaX: 0, deltaY: 3, deltaMode: 1 }), 0.83)
  assert.equal(sheetWheelZoomRatio(1, { deltaX: 4, deltaY: 1, deltaMode: 0 }), 0.97)
  assert.equal(sheetWheelZoomRatio(1, { deltaX: 0, deltaY: 0, deltaMode: 0, wheelDelta: 120 }), 1.14)
  assert.equal(sheetWheelZoomRatio(3.97, { deltaX: 0, deltaY: -1, deltaMode: 2 }), 4)
})

test('formula reference gestures use operand/token positions, skip foreign/literal guides, and keep absolute markers', () => {
  assert.deepEqual(sheetFormulaReferenceSlot('=SUM(', { start: 5, end: 5 }), { start: 5, end: 5 })
  assert.equal(sheetFormulaReferenceSlot('="A1+', { start: 5, end: 5 }), undefined)
  assert.equal(sheetFormulaReferenceSlot('=Table[A1+', { start: 10, end: 10 }), undefined)
  assert.equal(sheetFormulaReferenceSlot('=SUM(32)', { start: 5, end: 5 }), undefined)
  const formula = `=SUM($A$1,B2:B3,"D4",'Peer'!C2,E:E)`
  const references = scanFormulaReferenceAreas(formula)
  const slot = sheetFormulaReferenceSlot(formula, { start: 6, end: 6 }, references)
  assert.equal(formula.slice(slot.start, slot.end), '$A$1')
  const ranges = sheetFormulaReferenceGuides(references, { name: 'Main', rowCount: 20, columnCount: 10 }).map(guide => guide.range)
  assert.equal(ranges.length, 3)
  assert.deepEqual(ranges.map(range => range.rangeType), [0, 0, 2])
  assert.equal(sheetFormulaPickedAddress(ranges[1], slot.previous), '$B$2:$B$3')
  assert.equal(sheetFormulaPickedAddress(ranges[2]), 'E:E')
})

test('peer-sheet guides stay on their declared sheet and qualifiers escape apostrophes without losing absolute markers', () => {
  const refs = scanFormulaReferenceAreas(`=SUM($A$1,'Peer''s data'!$B2:C$3,Main!D4)`)
  const main = { name: 'Main', rowCount: 20, columnCount: 10 }
  const peer = { ...main, name: "Peer's data" }
  assert.deepEqual(sheetFormulaReferenceGuides(refs, peer, main.name).map(guide => guide.source), [10])
  assert.equal(sheetFormulaReferenceGuides(refs, main, main.name).length, 2)
  const previous = refs[1].area
  assert.equal(sheetFormulaPickedAddress({ startRow: 4, endRow: 7, startColumn: 2, endColumn: 4 }, previous, peer.name), "'Peer''s data'!$C5:E$8")
})

test('function-parameter reference selection replaces only the active token, rejects literal and IME positions, and preserves all other arguments', () => {
  const request = { id: 7, text: 'A1+$B$2', start: 4, end: 4, composing: false }
  const range = { startRow: 2, endRow: 4, startColumn: 2, endColumn: 2 }
  assert.deepEqual(sheetFunctionReferenceSlot(request), { start: 3, end: 7, previous: scanFormulaReferenceAreas('=$B$2')[0].area })
  assert.deepEqual(sheetFunctionPickedReference(request, range, "Peer's data"), {
    id: 7, text: "A1+'Peer''s data'!$C$3:$C$5", caret: 27,
  })
  assert.equal(sheetFunctionPickedReference({ ...request, composing: true }, range), undefined)
  assert.equal(sheetFunctionPickedReference({ ...request, text: '"A1"', start: 2, end: 2 }, range), undefined)
  assert.deepEqual(sheetFunctionPickedReference({ ...request, text: '', start: 0, end: 0 }, range), { id: 7, text: 'C3:C5', caret: 5 })
  assert.deepEqual(sheetFunctionPickedReference({ ...request, text: '42', start: 0, end: 2 }, range), { id: 7, text: 'C3:C5', caret: 5 })
})

test('function argument validation accepts only captured external areas and keeps the file qualifier in the draft', () => {
  const filename = "Quarter's Source.xlsx", sheetName = "O'Neil Data"
  const original = "'[Quarter''s Source.xlsx]O''Neil Data'!$A$1:$A$2"
  const references = [{ filename, sheetName, range: { startRow: 0, endRow: 1, startCol: 0, endCol: 0 } }]
  const entry = SHEET_FUNCTION_CATALOG.find(entry => entry.name === 'SUM'), slots = sheetFunctionArgumentSlots(entry, 1)
  assert.deepEqual(splitSheetFunctionArguments(`${original},"comma,value"`, references), [original, '"comma,value"'])
  assert.equal(joinSheetFunctionArguments(entry, slots, { [slots[0].id]: original }, references), original)
  assert.equal(buildSheetFunctionFormula('SUM', original, references), `=SUM(${original})`)
  assert.throws(() => buildSheetFunctionFormula('SUM', original), /参数语法无效/)
  assert.throws(() => buildSheetFunctionFormula('SUM', original.replace('$A$2', '$A$3'), references), /参数语法无效/)
})

test('reapplying the current valid highlight token succeeds while duplicate enable is a no-op', t => {
  const { api, studio } = createOffice(t)
  const value = 'highlight.background.1'
  const before = structuredClone(studio.editor.history.captureSavepoint(api.getActiveWorkbook().getId()))
  for (let index = 0; index < 2; index++) assert.equal(api.executeCommandSync(SHEET_CROSSHAIR_OPERATIONS.setColor, { value }), true)
  assert.equal(api.executeCommandSync(SHEET_CROSSHAIR_OPERATIONS.enable, undefined), false)
  assert.deepEqual(studio.getSheetCrosshairState(), { enabled: true, token: value })
  assert.deepEqual(studio.editor.history.captureSavepoint(api.getActiveWorkbook().getId()), before)
})
