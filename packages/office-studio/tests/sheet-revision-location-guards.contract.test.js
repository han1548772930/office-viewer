import assert from 'node:assert/strict'
import { test } from 'vitest'
import { transformSheetAxisIdentities } from '../src/features/sheet-workbench/sheet-axis-identities.ts'
import { createBlankWorkbook } from '../src/domain/model.ts'
import { appendWorkbookRevisionDecision, workbookReviewRows, workbookRevisionLocation, workbookRevisionAxisEdit } from '../src/features/sheet-protection/workbook-revision-review.ts'

function fixture(entry) {
  const workbook = createBlankWorkbook(), sheet = workbook.sheets[0]
  workbook.metadata = { nativeWorkbookRevisions: { version: 1, sheets: [{ sheetKey: sheet.id, nativeId: 1 }], entries: [
    { logId: 'L', revisionId: 1, nativeSheetId: 1, canReject: true, ...entry },
  ] } }
  return { workbook, sheet, read: () => workbookReviewRows(workbook, { canView: () => true, canEdit: () => true })[0] }
}

test('review will not offer an inverse cut that expands the recorded destination into an adjacent merge', () => {
  const range = (startCol, endCol) => ({ startRow: 0, endRow: 0, startCol, endCol })
  const { sheet, read } = fixture({ kind: 'rm', cellMove: { locationsCurrent: true, sourceNativeSheetId: 1,
    sourceAddress: 'A1:B1', source: range(0, 1), destination: range(4, 5) } })
  for (const merge of [range(3, 4), range(5, 6), { ...range(4, 5), endRow: 1 }]) {
    sheet.mergedRanges = [merge]
    const row = read()
    assert.equal(row.canAccept, true)
    assert.equal(row.canReject, false)
    assert.deepEqual(workbookRevisionLocation(row).range, range(4, 5))
    assert.deepEqual(workbookRevisionLocation(row, 'source').range, range(0, 1))
  }
  sheet.mergedRanges = [range(4, 5)]
  assert.equal(read().canReject, true)
})

test('malformed projected intervals cannot reach the selection or restore path', () => {
  for (const currentInterval of [{ start: -1, end: 2 }, { start: 2, end: 1 }, { start: 1.5, end: 2 }, { start: 0, end: 16384 }]) {
    const { read } = fixture({ kind: 'rrc', rowColumn: { action: 'deleteCol', start: 0, end: 1, currentInterval } })
    const row = read()
    assert.equal(workbookRevisionLocation(row), undefined)
    assert.equal(row.canReject, false)
  }
})

test('a cell now covered by a merge remains locatable but cannot restore through the visible owner', () => {
  const { sheet, read } = fixture({ kind: 'rcc', address: 'B2', before: { value: 7 }, after: { value: null } })
  sheet.mergedRanges = [{ startRow: 0, endRow: 1, startCol: 0, endCol: 1 }]
  const covered = read()
  assert.equal(covered.canReject, false)
  assert.equal(covered.canAccept, true)
  assert.deepEqual(workbookRevisionLocation(covered).range, { startRow: 1, endRow: 1, startCol: 1, endCol: 1 })
  sheet.mergedRanges = [{ startRow: 1, endRow: 2, startCol: 1, endCol: 2 }]
  assert.equal(read().canReject, true)
})


test('historical single-cell access includes all visible merged owner coordinates', () => {
  const { workbook, sheet } = fixture({ kind: 'rcc', address: 'B2', before: { value: 7 }, after: { value: null } })
  sheet.mergedRanges = [{ startRow: 1, startCol: 1, endRow: 2, endCol: 2 }]
  const onlyRecorded = (_, range) => range?.endRow === 1 && range.endCol === 1
  assert.equal(workbookReviewRows(workbook, { canView: onlyRecorded, canEdit: () => true }).length, 0)
  const [row] = workbookReviewRows(workbook, { canView: () => true, canEdit: onlyRecorded })
  assert.equal(row.canAccept, false); assert.equal(row.canReject, false)
  assert.equal(workbookRevisionLocation(row).range.startCol, 1)
})

test('returning deleted axes never places a restored value under a new merge', () => {
  for (const action of ['deleteRow', 'deleteCol']) {
    const { sheet, read } = fixture({ kind: 'rrc', rowColumn: { action, start: 1, end: 1,
      removedCells: [{ row: 1, column: 1, cell: { value: 12, dataType: 'number' } }] } })
    sheet.mergedRanges = [{ startRow: 0, startCol: 0, endRow: 1, endCol: 1 }]
    assert.equal(read().canAccept, true); assert.equal(read().canReject, false)
    sheet.mergedRanges = [{ startRow: 1, startCol: 1, endRow: 2, endCol: 2 }]
    assert.equal(read().canReject, true)
  }
})

test('inverse insertion protects the exact tail band including sparse author state', () => {
  for (const row of [true, false]) {
    const last = row ? 1048575 : 16383
    const { sheet, read } = fixture({ kind: 'rrc', rowColumn: { action: row ? 'deleteRow' : 'deleteCol', start: 1, end: 2 } })
    const at = index => row ? { row: index, col: 0 } : { row: 0, col: index }
    sheet.cellNotes = [at(last - 2)]
    assert.equal(read().canReject, true)
    sheet.cellNotes = [at(last - 1)]
    assert.equal(read().canReject, false)
    assert.equal(read().canAccept, true)
    sheet.cellNotes = []
    sheet.cells.tail = { ...at(last), value: 0 }
    assert.equal(read().canReject, false)
    delete sheet.cells.tail
    sheet[row ? 'rowHeightSpans' : 'columnWidthSpans'] = [{ start: last - 3, end: last, value: 34 }]
    assert.equal(read().canReject, false)
  }
})

test('a later manual hide, grouping or validation area prevents destructive inverse deletion', () => {
  const { sheet, read } = fixture({ kind: 'rrc', rowColumn: { action: 'insertCol', start: 1, end: 2 } })
  sheet.hiddenColumns = [1]
  assert.equal(read().canReject, false)
  sheet.hiddenColumns = []
  sheet.outline = { groups: [{ axis: 'column', start: 2, end: 3 }] }
  assert.equal(read().canReject, false)
  sheet.outline.groups = []
  const area = { startRow: 0, endRow: 100, startCol: 1, endCol: 2 }
  sheet.dataValidations = [{ ranges: [area] }]
  assert.equal(read().canReject, false)
  area.endCol = 3
  assert.equal(read().canReject, true)
})


test('cell history follows a cross-sheet move only when all visited cells are authorized', () => {
  const { workbook, sheet, read } = fixture({ kind: 'rcc', address: 'B2', currentAddress: 'C3',
    before: { value: 1, dataType: 'number' }, after: { value: 8, dataType: 'number' },
    cellPath: [{ nativeSheetId: 1, address: 'B2' }, { nativeSheetId: 2, address: 'C3' }] })
  const target = { ...structuredClone(sheet), id: 'destination', name: 'Destination', cells: { '2:2': { row: 2, col: 2, value: 8 } } }
  workbook.sheets.push(target)
  workbook.metadata.nativeWorkbookRevisions.sheets.push({ nativeId: 2, sheetKey: target.id })
  const row = read()
  assert.equal(row.nativeSheetId, 1)
  assert.equal(row.canReject, true)
  assert.equal(workbookRevisionLocation(row).sheetId, target.id)
  row.cellPath[0].address = 'A1'
  assert.equal(read().cellPath[0].address, 'B2')
  for (const denied of [sheet, target]) {
    assert.equal(workbookReviewRows(workbook, { canView: host => host !== denied, canEdit: () => true }).length, 0)
    const [limited] = workbookReviewRows(workbook, { canView: () => true, canEdit: host => host !== denied })
    assert.equal(limited.canAccept, false)
    assert.equal(limited.canReject, false)
  }
  target.visible = false
  assert.equal(read().canLocate, false)
  workbook.sheets.pop()
  assert.equal(read(), undefined)
})

test('axis rejection uses the live band and refuses a stale snapshot or split interval', () => {
  const change = { action: 'deleteRow', start: 3, end: 4, currentInterval: { start: 4, end: 4 },
    removedCells: [{ row: 5, column: 2, cell: { value: 7, dataType: 'number' } }] }
  const { read, workbook } = fixture({ kind: 'rrc', rowColumn: change })
  const row = read()
  assert.equal(row.canReject, true)
  assert.deepEqual(workbookRevisionAxisEdit(row), { axis: 'row', kind: 'insert', start: 4, count: 2 })
  assert.equal(workbookRevisionLocation(row).range.startRow, 4)
  const [restricted] = workbookReviewRows(workbook, { canView: () => true, canEdit: (_, range) => range?.endRow < 5 })
  assert.equal(restricted.canReject, false)
  change.removedCells[0].row = 3
  assert.equal(read().canReject, false)
  change.currentInterval = null
  assert.equal(read().canReject, false)
  assert.equal(workbookRevisionLocation(read()), undefined)
})

test('rejecting a cross-sheet cut updates pending cell locations and keeps every owner in the authorization path', () => {
  const { workbook, sheet } = fixture({ kind: 'rcc', address: 'B2', currentAddress: 'E6',
    cellPath: [{ nativeSheetId: 1, address: 'B2' }, { nativeSheetId: 2, address: 'E6' }],
    before: { value: 5, dataType: 'number' }, after: { value: null, dataType: 'blank' } })
  const other = { ...structuredClone(sheet), id: 'other', name: 'Other' }
  workbook.sheets.push(other)
  const source = workbook.metadata.nativeWorkbookRevisions
  source.sheets.push({ sheetKey: other.id, nativeId: 2 })
  source.entries.push({ logId: 'L', revisionId: 2, nativeSheetId: 2, kind: 'rm', canReject: true,
    cellMove: { sourceNativeSheetId: 1, locationsCurrent: true, sourceAddress: 'A1:B2',
      source: { startRow: 0, endRow: 1, startCol: 0, endCol: 1 }, destination: { startRow: 4, endRow: 5, startCol: 3, endCol: 4 } } })
  const access = { canView: () => true, canEdit: () => true }
  const [move] = workbookReviewRows(workbook, access)
  appendWorkbookRevisionDecision(workbook, move, 'reject', 'reviewer')
  const row = workbookReviewRows(workbook, access).find(item => item.kind === 'rcc')
  assert.equal(row.sheetId, sheet.id); assert.equal(row.currentAddress, 'B2')
  assert.deepEqual(row.cellPath.map(point => point.nativeSheetId), [1, 2, 1])
  assert.equal(source.entries[0].currentAddress, 'E6')
  assert.equal(workbookReviewRows(workbook, { ...access, canView: host => host !== other }).length, 0)
})


test('returning a cut rebinds pending formula snapshots inside and outside it without editing the source log', () => {
  const { workbook, sheet } = fixture({ kind: 'rcc', address: 'K1', currentAddress: 'K1',
    before: { value: 1, formula: '=SUM($F6:E$5)', dataType: 'number' },
    after: { value: 2, formula: '=E5+2', dataType: 'number' } })
  const source = workbook.metadata.nativeWorkbookRevisions
  source.entries.push({ ...source.entries[0], revisionId: 2, address: 'B2', currentAddress: 'F6',
    cellPath: [{ nativeSheetId: 1, address: 'B2' }, { nativeSheetId: 1, address: 'F6' }] })
  source.entries.push({ ...source.entries[0], revisionId: 3, address: 'K2', currentAddress: 'K2',
    before: { value: 1, formula: '=SUM(E5:G6)', dataType: 'number' } })
  source.entries.push({ logId: 'L', revisionId: 4, nativeSheetId: 1, kind: 'rm', canReject: true,
    cellMove: { sourceNativeSheetId: 1, locationsCurrent: true, sourceAddress: 'A1:B2',
      source: { startRow: 0, endRow: 1, startCol: 0, endCol: 1 }, destination: { startRow: 4, endRow: 5, startCol: 4, endCol: 5 } } })
  const access = { canView: () => true, canEdit: () => true }
  const [move] = workbookReviewRows(workbook, access)
  for (const key of ['0:10', '1:1', '1:10']) sheet.cells[key] = { formula: '=A1+2', value: 2 }
  appendWorkbookRevisionDecision(workbook, move, 'reject', 'reviewer')
  const [partial, inside, outside] = workbookReviewRows(workbook, access).filter(row => row.kind === 'rcc')
  assert.equal(partial.canReject, false)
  assert.equal(inside.currentAddress, 'B2')
  for (const entry of [inside, outside]) {
    assert.equal(entry.canReject, true)
    assert.equal(entry.before.formula, '=SUM($B2:A$1)')
    assert.equal(entry.after.formula, '=A1+2')
  }
  assert.equal(source.entries[0].after.formula, '=E5+2')
})


test('a rejected rename rebinds pending cells and deleted bands while preserving literal labels', () => {
  const snapshot = { value: 7, formula: '=Sales!B2+LEN("Sales!B2")', dataType: 'number' }
  const { workbook, sheet } = fixture({ kind: 'rcc', address: 'K1', before: snapshot, after: snapshot })
  const target = { ...structuredClone(sheet), id: 'data', name: 'Sales' }
  workbook.sheets.push(target)
  const source = workbook.metadata.nativeWorkbookRevisions
  source.sheets.push({ sheetKey: 'data', nativeId: 2 })
  source.entries.push({ logId: 'L', revisionId: 2, nativeSheetId: 1, kind: 'rrc', canReject: true,
    rowColumn: { action: 'deleteRow', start: 3, end: 3, currentInterval: { start: 3, end: 3 },
      removedCells: [{ row: 3, column: 0, cell: snapshot }] } })
  source.entries.push({ logId: 'L', revisionId: 3, nativeSheetId: 2, kind: 'rsnm', canReject: true,
    sheetRename: { previousName: "O'Neil", currentName: 'Sales' } })
  const access = { canView: () => true, canEdit: () => true }
  const [rename] = workbookReviewRows(workbook, access)
  target.name = "O'Neil"
  const formula = `='O''Neil'!B2+LEN("Sales!B2")`
  sheet.cells['0:10'] = { row: 0, col: 10, formula, value: 7 }
  appendWorkbookRevisionDecision(workbook, rename, 'reject', 'reviewer')
  const [, band, cell] = workbookReviewRows(workbook, access)
  assert.equal(cell.canReject, true)
  assert.equal(cell.before.formula, formula)
  assert.equal(band.rowColumn.removedCells[0].cell.formula, formula)
  assert.equal(snapshot.formula, '=Sales!B2+LEN("Sales!B2")')
})

test('returning cuts lifts each end independently above a deleted row or column', () => {
  for (const [action, start, origin, target, formula, expected] of [
    ['deleteRow', 3, [4, 2], [7, 3], '=D$9+D8', '=C$6+D8'],
    ['deleteCol', 3, [1, 5], [2, 0], '=$A3+F2', '=$G2+F2'],
  ]) {
    const range = ([row, col]) => ({ startRow: row, endRow: row, startCol: col, endCol: col })
    const cell = { dataType: 'number', value: 1, formula }
    const { workbook } = fixture({ kind: 'rrc', rowColumn: { action, start, end: start,
      currentInterval: { start, end: start }, removedCells: [{ row: 3, column: 3, cell }] } })
    const source = workbook.metadata.nativeWorkbookRevisions
    source.entries.push({ logId: 'L', revisionId: 2, nativeSheetId: 1, kind: 'rm', canReject: true,
      cellMove: { sourceNativeSheetId: 1, locationsCurrent: true, sourceAddress: action === 'deleteRow' ? 'C5' : 'F2',
        source: range(origin), destination: range(target) } })
    const [move] = workbookReviewRows(workbook, { canView: () => true, canEdit: () => true })
    appendWorkbookRevisionDecision(workbook, move, 'reject', 'reviewer')
    const [restored] = workbook.metadata.nativeWorkbookRevisions.entries
    assert.equal(restored.rowColumn.removedCells[0].cell.formula, expected)
    assert.equal(cell.formula, formula)
  }
})

test('a repeated worksheet caption cannot skip an intervening rename and acceptance stops the chain', () => {
  for (const accept of [true, false]) {
    const { workbook, sheet } = fixture({ kind: 'rsnm', sheetRename: { previousName: 'Start', currentName: 'Repeat' } })
    const source = workbook.metadata.nativeWorkbookRevisions
    source.entries.push({ ...source.entries[0], revisionId: 2, sheetRename: { previousName: 'Repeat', currentName: 'Middle' } },
      { ...source.entries[0], revisionId: 3, sheetRename: { previousName: 'Middle', currentName: 'Repeat' } })
    sheet.name = 'Repeat'
    const rows = () => workbookReviewRows(workbook, { canView: () => true, canEdit: () => true })
    assert.deepEqual(rows().map(entry => entry.canReject), [true,false,false])
    const [last] = rows()
    sheet.name = 'Middle'
    appendWorkbookRevisionDecision(workbook, last, 'reject', 'reviewer')
    assert.deepEqual(rows().map(entry => entry.canReject), [false,true,false])
    const middle = rows()[1]
    if (!accept) sheet.name = 'Repeat'
    appendWorkbookRevisionDecision(workbook, middle, accept ? 'accept' : 'reject', 'reviewer')
    sheet.name = 'Repeat'
    assert.deepEqual(rows().map(entry => entry.canReject), [false,false,!accept])
  }
})

const reviewAll = { canView: () => true, canEdit: () => true }
function returnBand(workbook, sheet, revisionId) {
  const band = workbookReviewRows(workbook, reviewAll).find(row => row.revisionId === revisionId)
  assert.equal(band.canReject, true)
  transformSheetAxisIdentities(sheet, workbookRevisionAxisEdit(band))
  appendWorkbookRevisionDecision(workbook, band, 'reject', 'R')
}

test('returned axes rebase historical cells, formulas, movement and permissions only on intact identities', () => {
  const { workbook, sheet } = fixture({ kind: 'rcc', address: 'K8', currentAddress: 'K7',
    before: { value: null, formula: '=$C6+1' }, after: { value: null, formula: '=C6+2' } })
  const point = (row, col) => ({ startRow: row, endRow: row, startCol: col, endCol: col })
  const entries = workbook.metadata.nativeWorkbookRevisions.entries
  entries.push({ kind: 'rm', logId: 'L', revisionId: 2, nativeSheetId: 1, canReject: true,
    cellMove: { sourceNativeSheetId: 1, sourceAddress: 'A5', source: point(3, 0), destination: point(5, 2), locationsCurrent: true } },
    { kind: 'rrc', logId: 'L', revisionId: 3, nativeSheetId: 1, canReject: true, rowColumn: { action: 'deleteRow', start: 1, end: 1 } })
  returnBand(workbook, sheet, 3)
  sheet.cells['7:10'] = { row: 7, col: 10, value: null, formula: '=C7+2' }
  const [, move, cell] = workbookReviewRows(workbook, reviewAll)
  assert.equal(cell.canReject, true)
  assert.equal(cell.currentAddress, 'K8')
  assert.equal(cell.before.formula, '=$C7+1')
  assert.equal(entries[0].currentAddress, 'K7')
  assert.equal(move.canReject, true)
  assert.deepEqual(move.moveTargets.source, point(4, 0))
  assert.deepEqual(move.moveTargets.destination, point(6, 2))
  assert.equal(workbookReviewRows(workbook, { ...reviewAll, canEdit: (_, range) => range?.startRow !== 7 }).at(-1).canReject, false)
  appendWorkbookRevisionDecision(workbook, move, 'reject', 'R')
  sheet.cells['7:10'].formula = '=A5+2'
  const projected = workbookReviewRows(workbook, reviewAll).at(-1)
  assert.equal(projected.canReject, true)
  assert.equal(projected.before.formula, '=$A5+1')
  transformSheetAxisIdentities(sheet, { axis: 'row', kind: 'insert', start: 11, count: 1 })
  assert.equal(workbookReviewRows(workbook, reviewAll).at(-1).canReject, false)
})

test('returning a row first rebases a deleted column snapshot and then the live cell on both axes', () => {
  const { workbook, sheet } = fixture({ kind: 'rcc', address: 'E7', currentAddress: 'D6', before: { value: 1 }, after: { value: 2 } })
  const band = { kind: 'rrc', logId: 'L', nativeSheetId: 1, canReject: true }
  workbook.metadata.nativeWorkbookRevisions.entries.push({ ...band, revisionId: 2, rowColumn: { action: 'deleteCol', start: 1, end: 1,
    removedCells: [{ row: 4, column: 1, cell: { value: null, formula: '=A4+1' } }] } },
    { ...band, revisionId: 3, rowColumn: { action: 'deleteRow', start: 1, end: 1 } })
  returnBand(workbook, sheet, 3)
  const [, column] = workbookReviewRows(workbook, reviewAll)
  assert.equal(column.rowColumn.removedCells[0].row, 5)
  assert.equal(column.rowColumn.removedCells[0].cell.formula, '=A5+1')
  returnBand(workbook, sheet, 2)
  sheet.cells['6:4'] = { row: 6, col: 4, value: 2 }
  const cell = workbookReviewRows(workbook, reviewAll).at(-1)
  assert.equal(cell.currentAddress, 'E7')
  assert.equal(cell.canReject, true)
})


test('two separate row returns project snapshots in decision order and lift edits after the gap', () => {
  for (const order of [[3, 2], [2, 3]]) {
    const { workbook, sheet } = fixture({ kind: 'rcc', address: 'K10', currentAddress: 'K7', before: { value: 1 }, after: { value: 2 } })
    const band = { kind: 'rrc', logId: 'L', nativeSheetId: 1, canReject: true }
    const original = workbook.metadata.nativeWorkbookRevisions.entries
    original.push({ ...band, revisionId: 2, rowColumn: { action: 'deleteRow', start: 5, end: 6, currentInterval: { start: 4, end: 4 },
      removedCells: [{ row: 5, column: 1, cell: { value: null, formula: '=A4+1' } }] } },
      { ...band, revisionId: 3, rowColumn: { action: 'deleteRow', start: 1, end: 1,
        removedCells: [{ row: 1, column: 2, cell: { value: null, formula: '=A5+A6' } }] } })
    returnBand(workbook, sheet, order[0])
    const pending = workbookReviewRows(workbook, reviewAll).find(row => row.revisionId === order[1])
    const start = order[0] === 3 ? 5 : 1
    assert.equal(pending.canReject, true)
    assert.equal(workbookRevisionAxisEdit(pending).start, start)
    assert.equal(pending.liveRange.startRow, start)
    const [restored] = pending.rowColumn.removedCells
    assert.equal(restored.row, order[0] === 3 ? 6 : 1)
    assert.equal(restored.cell.formula, order[0] === 3 ? '=A5+1' : '=A5+A8')
    const restricted = workbookReviewRows(workbook, { ...reviewAll, canEdit: (_, range) => range?.startRow !== start })
    assert.equal(restricted.find(row => row.revisionId === order[1]).canReject, false)
    returnBand(workbook, sheet, order[1])
    sheet.cells['9:10'] = { row: 9, col: 10, value: 2 }
    const cell = workbookReviewRows(workbook, reviewAll).at(-1)
    assert.equal(cell.currentAddress, 'K10')
    assert.equal(cell.canReject, true)
    assert.equal(original[1].rowColumn.removedCells[0].cell.formula, '=A4+1')
    const generated = sheet.metadata.officeAxisIdentity.row.filter(run => run.origin !== 'original')
    generated[1].origin = generated[0].origin
    assert.equal(workbookReviewRows(workbook, reviewAll).at(-1).canReject, false)
  }
})

test('a later column return cannot split an inserted band or guess between identical gaps', () => {
  for (const [action, gap, allowed] of [['insertCol', 1, true], ['insertCol', 4, false], ['deleteCol', 3, false]]) {
    const { workbook, sheet, read } = fixture({ kind: 'rrc', rowColumn: { action, start: 3, end: 4,
      currentInterval: { start: 3, end: action === 'insertCol' ? 4 : 3 } } })
    workbook.metadata.nativeWorkbookRevisions.entries.push({ kind: 'rrc', logId: 'L', nativeSheetId: 1, revisionId: 2,
      canReject: true, rowColumn: { action: 'deleteCol', start: gap, end: gap } })
    returnBand(workbook, sheet, 2)
    assert.equal(read().reviewed, 'reject')
    const pending = workbookReviewRows(workbook, reviewAll).at(-1)
    assert.equal(pending.canReject, allowed)
    if (!allowed) continue
    assert.deepEqual(workbookRevisionAxisEdit(pending), { axis: 'column', kind: 'delete', start: 4, count: 2 })
    returnBand(workbook, sheet, 1)
    assert.ok(workbookReviewRows(workbook, reviewAll).every(row => row.reviewed === 'reject'))
  }
})

test('an implicit deletion gap stays locatable after a return inside its future footprint', () => {
  const { workbook, sheet } = fixture({ kind: 'rrc', rowColumn: { action: 'deleteCol', start: 3, end: 5 } })
  workbook.metadata.nativeWorkbookRevisions.entries.push({ kind: 'rrc', logId: 'L', nativeSheetId: 1, revisionId: 2,
    canReject: true, rowColumn: { action: 'deleteCol', start: 4, end: 4 } })
  returnBand(workbook, sheet, 2)
  const pending = workbookReviewRows(workbook, reviewAll).at(-1)
  assert.equal(pending.liveRange.startCol, 3)
  assert.equal(pending.liveRange.endCol, 3)
  assert.equal(pending.canReject, true)
  const restricted = workbookReviewRows(workbook, { ...reviewAll, canEdit: (_, range) => range?.endCol !== 5 })
  assert.equal(restricted.at(-1).canAccept, false)
})


test('a cross-sheet cut preserves self-contained formula snapshots, never unqualified names or implicit references', () => {
  for (const [formula, allowed, formulaOwnerNativeSheetId] of [
    [`=LET(total,SUM('O''Neil'!B1:B4),total+LEN("x,y"))`, true],
    ['=LET(total,SUM(B1:B4),total)', false],
    [`=SUM('O''Neil'!B1:B4)+LEN("A1")`, true], ['=2+3', true], ['=IF(1,"A1","x")', true],
    ['=IF(TRUE,IFERROR(#REF!,1.25E-3),FALSE)', true], ['=IFNA(#N/A,.5e+2)+ISERROR(#NAME?)', true],
    ['=AND(TRUE,NOT(FALSE),ISNUMBER(3))', true], ['=IFERROR(#REF!B2,0)', false],
    ['=IFERROR(#REF!$A$1,0)', false, 2], ['=IFERROR(#NAME?B2,0)', false, 2], ['=IFERROR(#NAME?,0)+#N/A', true, 2],
    ['=LET(rate,2,total,rate*4,TOTAL+rate)', true],
    ['=LET(rate,2,LET(rate,rate+1,rate)+rate)', true],
    ['=LET(f,LAMBDA(x,x+1),f(2))', true],
    ['=_xlfn.LET(_xlpm.x,2,_xlpm.x*3)', true],
    [`=SUM(_xlfn._xlws.FILTER('O''Neil'!B1:B4,'O''Neil'!B1:B4>0))`, true],
    [`=SUM(UNIQUE({1;1;2}))`, true],
    [`=ROWS(_xlfn._xlws.SORT(VSTACK({1;2},SEQUENCE(2))))`, true],
    [`=SUM(TAKE(SORTBY({1;2},{2;1}),1))`, true],
    [`=SUM(UNIQUE(B1:B4))`, false],
    [`=SUM(UNIQUE(FreeName))`, false],
    [`=SUM(FILTER(OFFSET(A1,1,0),TRUE))`, false],
    ['=SUM(Inventory[Cost])', true],
    ['=SUM(Inventory[[#Data],[A1]:[B2]])', true],
    ['=SUM(Inventory[@Cost])', false],
    ['=SUM(Inventory[[#This Row],[Cost]])', false],
    ['=SUM([Cost])', false],
    ['=Inventory[Cost]', false],
    [`=INDIRECT("'O''Neil'!$B$2")`, true],
    [`=SUM(_xlfn.INDIRECT("'O''Neil'!A1:B4",TRUE))`, true],
    [`=INDIRECT("'O''Neil'!A1:B4")`, false],
    ['=INDIRECT("[1]Other!A1")', false],
    ['=INDIRECT("Other!A1",FALSE)', false],
    ['=INDIRECT("Other!"&"A1")', false],
    [`=SUM(1)+SEQUENCE(2)`, false],
    [`=LET(SUM,LAMBDA(x,x),SUM(SEQUENCE(2)))`, false],
    [`=SUM(_xlfn._xlws.UNKNOWN({1;2}))`, false],
    ['=SUM(MAP({1,2;3,4},LAMBDA(n,n*2)))', true],
    ['=LET(x,1,IFNA(x,#N/A))', true],
    ['=LET(x,1,LET(y,x,LET(x,y,x))+x)', true],
    ['=LET(税率,2,应付,税率*3,应付)', true],
    ['=LET(单价,2,LET(单价,单价+1,单价)+单价)', true],
    ['=LET(計算,LAMBDA(係数,係数*2),計算(5))', true],
    ['=LET(Δείγμα,1,δείγμα+2)', true],
    ['=_xlfn.LET(_xlpm.税率,2,_xlpm.税率+1)', true],
    ['=LET(𠮷B2,4,𠮷B2*2)', true],
    ['=LET(éB2,2,ÉB2)', true],
    ['=LET(税率,税率+1,税率)', false],
    ['=LET(税率,1,税率)+税率', false],
    ['=LET(é,1,É,2,é)', false],
    ['=LET(数量,1,数量+单价)', false],
    ['=_xlfn.LET(_xlpm.税率,1,税率)', false],
    ['=LET(x,x+1,x)', false],
    ['=LET(x,y,y,2,x)', false],
    ['=LET(x,1,x)+x', false],
    ['=LET(x,1,LET(y,2,y))+y', false],
    ['=LET(x,1,x,2,x)', false],
    ['=LET(x,1)', false],
    ['=LAMBDA(x,x,x)', false],
    ['=LAMBDA(n,n+Rate)(1)', false],
    ['=_xlfn.LET(_xlpm.x,2,x)', false],
    ['=LET(x,2,OFFSET(x,0,0))', false],
    ['=LET(x,2,Unknown(x))', false],
    ['=LET(x,2,ROW())', false],
    ['=TRUE_RATE+1', false], ['=IFNA(Rate,1)', false], ['=ISNUMBER(ROW())', false],
    ['=SUM(B1:B4)', false], ['=Rate+1', false], ['=ROW()', false], ['=Custom(1)', false], ['=INDIRECT("A1")', false],
  ]) {
    const { workbook, sheet } = fixture({ kind: 'rcc', address: 'B2', currentAddress: 'E6', formulaOwnerNativeSheetId,
      cellPath: [{ nativeSheetId: 1, address: 'B2' }, { nativeSheetId: 2, address: 'E6' }],
      before: { value: 5, formula, dataType: 'number' }, after: { value: 7, formula: '=3+4', dataType: 'number' } })
    const other = { ...structuredClone(sheet), id: 'other', name: 'Other' }
    workbook.sheets.push(other, { ...structuredClone(sheet), id: 'third', name: "O'Neil" })
    const source = workbook.metadata.nativeWorkbookRevisions
    source.sheets.push({ sheetKey: other.id, nativeId: 2 }, { sheetKey: 'third', nativeId: 3 })
    source.entries.push({ logId: 'L', revisionId: 2, nativeSheetId: 2, kind: 'rm', canReject: true,
      cellMove: { sourceNativeSheetId: 1, locationsCurrent: true, sourceAddress: 'B2',
        source: { startRow: 1, endRow: 1, startCol: 1, endCol: 1 }, destination: { startRow: 5, endRow: 5, startCol: 4, endCol: 4 } } })
    other.cells['5:4'] = { row: 5, col: 4, formula: '=3+4', value: 7 }
    const [move, pending] = workbookReviewRows(workbook, reviewAll)
    assert.equal(pending.canReject, allowed, formula)
    assert.equal(move.canReject, true)
    delete other.cells['5:4']
    sheet.cells['1:1'] = { row: 1, col: 1, formula: '=3+4', value: 7 }
    appendWorkbookRevisionDecision(workbook, move, 'reject', 'reviewer')
    const returned = workbookReviewRows(workbook, reviewAll).at(-1)
    assert.equal(returned.currentAddress, 'B2')
    assert.equal(returned.before.formula, formula)
    assert.equal(returned.canReject, allowed, formula)
    assert.equal(workbookReviewRows(workbook, { ...reviewAll, canEdit: host => host !== other }).at(-1).canReject, false)
  }
})


test('returning an axis distinguishes lost references from error literals in the historical pair', () => {
  for (const [before, expected] of [
    ['=A3+LEN("#REF!")', '=A4+LEN("#REF!")'],
    ['=IF(1,A3,#REF!)', '=IF(1,A4,#REF!)'],
    ['=SUM(A3:A1048576)+LEN("#REF!")', undefined],
  ]) {
    const { workbook, sheet } = fixture({ kind: 'rcc', address: 'K8', currentAddress: 'K7',
      before: { value: null, formula: before }, after: { value: null, formula: '=B3+LEN("#REF!")' } })
    workbook.metadata.nativeWorkbookRevisions.entries.push({ kind: 'rrc', logId: 'L', revisionId: 2, nativeSheetId: 1,
      canReject: true, rowColumn: { action: 'deleteRow', start: 1, end: 1 } })
    returnBand(workbook, sheet, 2)
    sheet.cells['7:10'] = { row: 7, col: 10, value: null, formula: '=B4+LEN("#REF!")' }
    const pending = workbookReviewRows(workbook, reviewAll).at(-1)
    assert.equal(pending.canReject, expected !== undefined, before)
    assert.equal(pending.before.formula, expected ?? before)
    assert.equal(pending.after.formula, expected ? '=B4+LEN("#REF!")' : '=B3+LEN("#REF!")')
    assert.equal(workbookReviewRows(workbook, { ...reviewAll, canEdit: (_, range) => range?.startRow !== 7 }).at(-1).canReject, false)
  }
})


test('returning a cross-sheet cut moves complete operands and blocks partial or overwritten operands', () => {
  for (const [formula, expected] of [
    ["=SUM('O''Neil'!$E7:'O''Neil'!D$5)", '=SUM(Data!$B3:Data!A$1)'],
    ["=SUM('O''Neil'!D5:E7)", '=SUM(Data!A1:B3)'],
    ["=SUM('O''Neil'!D5:F7)", undefined], ['=Data!A2', undefined],
  ]) {
    const { workbook, sheet } = fixture({ kind: 'rcc', address: 'K8', before: { value: null, formula },
      after: { value: null, formula: "='O''Neil'!E7+1" } })
    const origins = workbook.metadata.nativeWorkbookRevisions
    for (const [name, nativeId] of [['Data', 2], ["O'Neil", 3]]) {
      workbook.sheets.push({ ...structuredClone(sheet), id: name, name })
      origins.sheets.push({ nativeId, sheetKey: name })
    }
    origins.entries.push({ logId: 'L', revisionId: 2, nativeSheetId: 3, kind: 'rm', canReject: true,
      cellMove: { sourceNativeSheetId: 2, locationsCurrent: true, sourceAddress: 'A1:B3',
        source: { startRow: 0, endRow: 2, startCol: 0, endCol: 1 }, destination: { startRow: 4, endRow: 6, startCol: 3, endCol: 4 } } })
    const [move] = workbookReviewRows(workbook, reviewAll)
    assert.equal(move.canReject, true)
    sheet.cells['7:10'] = { row: 7, col: 10, value: null, formula: '=Data!B3+1' }
    appendWorkbookRevisionDecision(workbook, move, 'reject', 'R')
    const pending = workbookReviewRows(workbook, reviewAll).at(-1)
    assert.equal(pending.canReject, expected !== undefined, formula)
    assert.equal(pending.before.formula, expected ?? formula)
    if (expected) assert.equal(pending.after.formula, '=Data!B3+1')
  }
})


test('only a bound historical formula follows an inverse cut with implicit local and stationary operands', () => {
  for (const bound of [undefined, 1, 2]) {
    const { workbook, sheet } = fixture({ kind: 'rcc', address: 'A1', currentAddress: 'D5', formulaOwnerNativeSheetId: bound,
      cellPath: [{ nativeSheetId: 1, address: 'A1' }, { nativeSheetId: 2, address: 'D5' }],
      before: { value: null, formula: '=SUM($E5:E$6)+K1' }, after: { value: null, formula: '=E5+K1' } })
    const other = { ...structuredClone(sheet), id: 'other', name: "O'Neil" }
    workbook.sheets.push(other)
    const source = workbook.metadata.nativeWorkbookRevisions
    source.sheets.push({ sheetKey: other.id, nativeId: 2 })
    source.entries.push({ logId: 'L', revisionId: 2, nativeSheetId: 2, kind: 'rm', canReject: true,
      cellMove: { sourceNativeSheetId: 1, locationsCurrent: true, sourceAddress: 'A1:B2',
        source: { startRow: 0, endRow: 1, startCol: 0, endCol: 1 }, destination: { startRow: 4, endRow: 5, startCol: 3, endCol: 4 } } })
    other.cells['4:3'] = { row: 4, col: 3, formula: '=E5+K1', value: null }
    const [move, pending] = workbookReviewRows(workbook, reviewAll)
    assert.equal(pending.canReject, bound === 2)
    assert.equal(move.canReject, true)
    delete other.cells['4:3']
    sheet.cells['0:0'] = { row: 0, col: 0, formula: "=B1+'O''Neil'!K1", value: null }
    appendWorkbookRevisionDecision(workbook, move, 'reject', 'R')
    const returned = workbookReviewRows(workbook, reviewAll).at(-1)
    assert.equal(returned.canReject, bound === 2)
    if (bound === 2) {
      assert.equal(returned.formulaOwnerNativeSheetId, 1)
      assert.equal(returned.before.formula, "=SUM($B1:B$2)+'O''Neil'!K1")
      assert.equal(returned.after.formula, "=B1+'O''Neil'!K1")
      assert.equal(workbookReviewRows(workbook, { ...reviewAll, canEdit: host => host !== other }).at(-1).canReject, false)
    } else {
      assert.equal(returned.before.formula, '=SUM($E5:E$6)+K1')
      assert.equal(returned.after.formula, '=E5+K1')
      assert.equal(returned.currentAddress, 'A1')
    }
  }
})


test('a pending deleted row lifts only the local side when its formula operand returns across sheets', () => {
  for (const [from, to, formula, expected] of [
    [1, 2, "='O''Neil'!D$8", '=Data!C$6'], [2, 1, '=Data!D$9', "='O''Neil'!C$5"],
  ]) {
    const { workbook, sheet } = fixture({ kind: 'rrc', rowColumn: { action: 'deleteRow', start: 3, end: 3,
      currentInterval: { start: 3, end: 3 }, removedCells: [{ row: 3, column: 1, cell: { value: null, formula } }] } })
    sheet.name = 'Data'
    workbook.sheets.push({ ...structuredClone(sheet), id: 'other', name: "O'Neil" })
    const source = workbook.metadata.nativeWorkbookRevisions
    source.sheets.push({ sheetKey: 'other', nativeId: 2 })
    source.entries.push({ logId: 'L', revisionId: 2, nativeSheetId: to, kind: 'rm', canReject: true,
      cellMove: { locationsCurrent: true, sourceNativeSheetId: from, sourceAddress: 'C5',
        source: { startRow: 4, endRow: 4, startCol: 2, endCol: 2 }, destination: { startRow: 7, endRow: 7, startCol: 3, endCol: 3 } } })
    const [move] = workbookReviewRows(workbook, reviewAll)
    assert.equal(move.canReject, true)
    appendWorkbookRevisionDecision(workbook, move, 'reject', 'R')
    const [band] = workbook.metadata.nativeWorkbookRevisions.entries
    assert.equal(band.canReject, true)
    assert.equal(band.rowColumn.removedCells[0].cell.formula, expected)
    assert.equal(source.entries[0].rowColumn.removedCells[0].cell.formula, formula)
  }
})


test('lexical bindings and reference ownership survive inverse cuts as a pair', () => {
  const { workbook, sheet } = fixture({ kind: 'rcc', address: 'A1', currentAddress: 'D5', formulaOwnerNativeSheetId: 2,
    cellPath: [{ nativeSheetId: 1, address: 'A1' }, { nativeSheetId: 2, address: 'D5' }],
    before: { value: null, formula: '=LET(rate,E5,add,LAMBDA(n,n+rate),add(K1))' },
    after: { value: null, formula: '=LET(rate,E5,rate+1)' } })
  const other = { ...structuredClone(sheet), id: 'other', name: "O'Neil" }
  workbook.sheets.push(other)
  const source = workbook.metadata.nativeWorkbookRevisions
  source.sheets.push({ sheetKey: other.id, nativeId: 2 })
  source.entries.push({ logId: 'L', revisionId: 2, nativeSheetId: 2, kind: 'rm', canReject: true,
    cellMove: { sourceNativeSheetId: 1, locationsCurrent: true, sourceAddress: 'A1:B1',
      source: { startRow: 0, endRow: 0, startCol: 0, endCol: 1 }, destination: { startRow: 4, endRow: 4, startCol: 3, endCol: 4 } } })
  other.cells['4:3'] = { row: 4, col: 3, formula: '=LET(rate,E5,rate+1)', value: null }
  const [move, pending] = workbookReviewRows(workbook, reviewAll)
  assert.equal(pending.canReject, true)
  assert.equal(move.canReject, true)
  delete other.cells['4:3']
  sheet.cells['0:0'] = { row: 0, col: 0, formula: '=LET(rate,B1,rate+1)', value: null }
  appendWorkbookRevisionDecision(workbook, move, 'reject', 'R')
  const returned = workbookReviewRows(workbook, reviewAll).at(-1)
  assert.equal(returned.canReject, true)
  assert.equal(returned.before.formula, "=LET(rate,B1,add,LAMBDA(n,n+rate),add('O''Neil'!K1))")
  assert.equal(returned.after.formula, '=LET(rate,B1,rate+1)')
  assert.equal(returned.formulaOwnerNativeSheetId, 1)
  assert.equal(workbookReviewRows(workbook, { ...reviewAll, canEdit: host => host !== other }).at(-1).canReject, false)
})
