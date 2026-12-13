import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { captureSheetClipboard } from '../src/features/sheet-workbench/sheet-clipboard-data.ts'
import { iterateCrossWorkbookCutPlan } from '../src/features/sheet-workbench/sheet-clipboard-cross-workbook.ts'
import { drainSheetRangePlan } from '../src/features/sheet-workbench/sheet-range-execution.ts'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { EXTERNAL_LINK_PATH_TYPE, workbookExternalLinkTarget } from '../src/domain/sheet-external-links.ts'
import { readSparklineDateAxis } from '../src/features/sparkline/sparkline-date-axis.ts'

function fixture() {
  const source = createBlankWorkbook(), target = createBlankWorkbook()
  source.id = 'source'; source.name = 'source.xlsx'; target.id = 'target'; target.name = 'target.xlsx'
  source.calculationMode = target.calculationMode = 'manual'
  const sheet = source.sheets[0], destination = target.sheets[0]
  sheet.name = 'Source'; destination.name = 'Destination'
  source.sheets[0].cells['0:0'] = createCell(0, 0, 7)
  source.sheets[0].cells['0:1'] = { ...createCell(0, 1, 17), formula: '=A1+$D$1', dataType: 'formula' }
  source.sheets[0].cells['0:3'] = createCell(0, 3, 10)
  source.sheets[0].cells['2:0'] = { ...createCell(2, 0, 7), formula: '=$A$1', dataType: 'formula' }
  const location = { unitId: source.id, sheetId: sheet.id, range: { startRow: 0, endRow: 0, startCol: 0, endCol: 1 } }
  const destinationLocation = { unitId: target.id, sheetId: destination.id, range: { startRow: 3, endRow: 9, startCol: 2, endCol: 9 } }
  const clipboard = captureSheetClipboard(source, location, { copyType: 'cut', historyGeneration: 1 })
  const plan = () => drainSheetRangePlan(iterateCrossWorkbookCutPlan(source, target, destinationLocation, clipboard,
    { userId: 'local-user', sourceHistoryGeneration: 1 }))
  return { source, target, sheet, destination, location, destinationLocation, clipboard, plan }
}

test('cross workbook cut preserves origin, rebases references and returns independent candidates', () => {
  const f = fixture(), before = JSON.stringify([f.source, f.target]), result = f.plan()
  assert.equal(result.result.accepted, true)
  assert.equal(JSON.stringify([f.source, f.target]), before)
  assert.equal(result.source.sheets[0].cells['0:0'], undefined)
  assert.equal(result.target.sheets[0].cells['3:2'].value, 7)
  assert.equal(result.target.sheets[0].cells['3:3'].formula, "=Destination!C4+'[1]Source'!$D$1")
  assert.equal(result.source.sheets[0].cells['2:0'].formula, "='[1]Destination'!$C$4")
  assert.equal(workbookExternalLinkTarget(result.target.externalLinks.links[0]), 'source.xlsx')
  assert.equal(result.source.externalLinks.links[0].sheets[0].cells.find(cell => cell.row === 3 && cell.col === 2).value, '7')
  assert.deepEqual(result.result.ranges, [{ startRow: 3, endRow: 3, startCol: 2, endCol: 3 }])
})

test('name dependencies retain source scope, cycles and lexical shadowing', () => {
  const f = fixture()
  f.source.metadata = { definedNames: [{ name: 'amount', refersTo: '=Source!$D$1' }, { name: 'tax', refersTo: '=amount+1' }] }
  f.target.metadata = { definedNames: [{ name: 'amount', refersTo: '=99' }] }
  f.sheet.cells['0:1'].formula = '=LET(amount,1,amount+tax)'
  const clipboard = captureSheetClipboard(f.source, f.location, { copyType: 'cut', historyGeneration: 1 })
  const result = drainSheetRangePlan(iterateCrossWorkbookCutPlan(f.source, f.target, f.destinationLocation, clipboard, { userId: 'local-user', sourceHistoryGeneration: 1 }))
  assert.equal(result.target.sheets[0].cells['3:3'].formula, "=LET(amount,1,amount+'Destination'!tax)")
  assert.deepEqual(result.target.metadata.definedNames.map(name => [name.name, name.refersTo]),
    [['amount', '=99'], ['tax', "='Destination'!amount_move1+1"], ['amount_move1', "='[1]Source'!$D$1"]])
})

test('portable claims, a changed source or a reopened lifetime never clear content', () => {
  const f = fixture(), attempt = clipboard => drainSheetRangePlan(iterateCrossWorkbookCutPlan(f.source, f.target, f.destinationLocation,
    clipboard, { userId: 'local-user', sourceHistoryGeneration: 1 }))
  const stale = cloneModel(f.clipboard); stale.source.historyGeneration = 2
  assert.equal(attempt(stale).result.accepted, false)
  const portable = cloneModel(f.clipboard); portable.portable = true
  assert.equal(attempt(portable).result.accepted, false)
  f.sheet.cells['0:0'].value = 8
  assert.equal(attempt(f.clipboard).result.reason, 'stale-source')
  assert.equal(f.sheet.cells['0:0'].value, 8)
})

test('cross workbook cut migrates sparkline date axes and leaves source inputs linked to the source workbook', () => {
  const f = fixture()
  f.sheet.cells['0:1'].sparkline = { type: 'line', color: '#246fce', emptyCells: 'gap', axis: 'individual', sourceRange: 'Source!A1',
    officeSource: { version: 1, resolvedColors: {}, groupXml: '<x14:sparklineGroup xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main" dateAxis="1"><xm:f>Source!D1</xm:f></x14:sparklineGroup>' } }
  const clipboard = captureSheetClipboard(f.source, f.location, { copyType: 'cut', historyGeneration: 1 })
  const result = drainSheetRangePlan(iterateCrossWorkbookCutPlan(f.source, f.target, f.destinationLocation, clipboard,
    { userId: 'local-user', sourceHistoryGeneration: 1 }))
  const moved = result.target.sheets[0].cells['3:3'].sparkline
  assert.equal(moved.sourceRange, 'Destination!C4')
  assert.equal(readSparklineDateAxis(moved).source, "'[1]Source'!D1")
  assert.equal(readSparklineDateAxis(f.sheet.cells['0:1'].sparkline).source, 'Source!D1')
})

test('authored external slots are rebound once before introducing source links or importing local names', () => {
  const f = fixture(), link = name => ({ relationshipId: 'rId1', relationships: [{ id: 'rId1', kind: EXTERNAL_LINK_PATH_TYPE, target: name }],
    sheetNames: ['Remote'], sheets: [{ sheetId: 0, cells: [{ row: 0, col: 0, value: '9', kind: 'n' }] }],
    definedNames: [{ name: 'amount', refersTo: 'Remote!$A$1' }] })
  f.source.externalLinks = { links: [link('external.xlsx')] }
  f.target.externalLinks = { links: [link('unrelated.xlsx')] }
  f.source.metadata = { definedNames: [{ name: 'amount', refersTo: '=Source!D1' }] }
  f.sheet.cells['0:1'].formula = "='[1]Remote'!A1+[1]amount+amount+A1"
  const clipboard = captureSheetClipboard(f.source, f.location, { copyType: 'cut', historyGeneration: 1 })
  const result = drainSheetRangePlan(iterateCrossWorkbookCutPlan(f.source, f.target, f.destinationLocation, clipboard,
    { userId: 'local-user', sourceHistoryGeneration: 1 }))
  assert.equal(result.target.sheets[0].cells['3:3'].formula, "='[2]Remote'!A1+[2]amount+'Destination'!amount+Destination!C4")
  assert.deepEqual(result.target.externalLinks.links.map(workbookExternalLinkTarget), ['unrelated.xlsx', 'external.xlsx', 'source.xlsx'])
  assert.equal(result.target.metadata.definedNames[0].refersTo, "='[3]Source'!D1")
})

test('ordinary clipboard commands publish and undo both workbooks together', t => {
  const studio = new OfficeStudio(), f = fixture()
  t.onTestFinished(() => studio.dispose())
  studio.createWorkbook(f.source, false); studio.createWorkbook(f.target, false)
  studio.activateWorkbook(f.source.id)
  const cut = studio.executeCommandSync('sheet.command.cut', { unitId: f.source.id, sheetId: f.sheet.id, range: f.location.range })
  assert.equal(cut.accepted, true)
  studio.activateWorkbook(f.target.id)
  const pasted = studio.executeCommandSync('sheet.command.paste', { target: f.destinationLocation })
  assert.equal(pasted.accepted, true)
  assert.equal(studio.getWorkbookModel('source').sheets[0].cells['0:0'], undefined)
  assert.equal(studio.getWorkbookModel('target').sheets[0].cells['3:2'].value, 7)
  assert.equal(studio.sheetClipboard.clipboard, undefined)
  studio.executeCommandSync('sheet.command.undo', { unitId: 'target' })
  assert.equal(studio.getWorkbookModel('source').sheets[0].cells['0:0'].value, 7)
  assert.equal(studio.getWorkbookModel('target').sheets[0].cells['3:2'], undefined)
  studio.executeCommandSync('sheet.command.redo', { unitId: 'source' })
  assert.equal(studio.getWorkbookModel('source').sheets[0].cells['0:0'], undefined)
})

test('target permission rejection preserves both models and the pending cut', t => {
  const studio = new OfficeStudio(), f = fixture()
  t.onTestFinished(() => studio.dispose())
  studio.createWorkbook(f.source, false); studio.createWorkbook(f.target, false)
  studio.activateWorkbook(f.source.id)
  studio.executeCommandSync('sheet.command.cut', { unitId: f.source.id, sheetId: f.sheet.id, range: f.location.range })
  studio.activateWorkbook(f.target.id)
  const stop = studio.registerContentWriteGuard('target', candidate => { if (candidate) throw new Error('denied') })
  t.onTestFinished(() => stop.dispose())
  assert.throws(() => studio.executeCommandSync('sheet.command.paste', { target: f.destinationLocation }), /denied/)
  assert.equal(studio.getWorkbookModel('source').sheets[0].cells['0:0'].value, 7)
  assert.equal(studio.getWorkbookModel('target').sheets[0].cells['3:2'], undefined)
  assert.equal(studio.sheetClipboard.clipboard.copyType, 'cut')
})


test('a joint cut preserves discussion identities and author references, including replies on blank cells', () => {
  const f = fixture()
  const author = { id: '{10000000-0000-4000-8000-000000000001}', displayName: 'Li' }
  const other = { id: '{10000000-0000-4000-8000-000000000002}', displayName: 'Li' }
  const thread = { row: 0, col: 1, resolved: true,
    root: { id: '{10000000-0000-4000-8000-000000000003}', author, text: 'root' },
    replies: [{ id: '{10000000-0000-4000-8000-000000000004}', author: other, text: '@Li ok',
      mentions: [{ id: '{10000000-0000-4000-8000-000000000005}', start: 0, length: 3, person: author }] }] }
  delete f.sheet.cells['0:1']
  f.sheet.cellThreads = [thread]
  const snapshot = captureSheetClipboard(f.source, f.location, { copyType: 'cut', historyGeneration: 1 })
  const run = () => drainSheetRangePlan(iterateCrossWorkbookCutPlan(f.source, f.target, f.destinationLocation,
    snapshot, { userId: 'local-user', sourceHistoryGeneration: 1 }))
  const result = run()
  assert.equal(result.result.accepted, true)
  assert.deepEqual(result.source.sheets[0].cellThreads, [])
  assert.deepEqual(result.target.sheets[0].cellThreads, [{ ...thread, row: 3, col: 3 }])
  result.target.sheets[0].cellThreads[0].replies[0].mentions[0].person.displayName = 'edited'
  assert.equal(author.displayName, 'Li')
  assert.equal(f.sheet.cellThreads[0], thread)
  f.destination.cellThreads = [cloneModel(thread)]
  const before = JSON.stringify([f.source, f.target])
  assert.throws(run, /GUID/)
  assert.equal(JSON.stringify([f.source, f.target]), before)
  f.destination.cellThreads = [{ ...thread, replies: [], root: { ...thread.root,
    id: '{10000000-0000-4000-8000-000000000006}', author: { ...author, displayName: 'different' } } }]
  assert.throws(run, /GUID/)
  assert.equal(f.sheet.cellThreads[0], thread)
})
