import assert from 'node:assert/strict'
import { test } from 'vitest'
import { revisionStyleChanges, revisionStyleMatches } from '../src/features/sheet-protection/workbook-revision-style.ts'
import { bindImportedWorkbookRevisions } from '../src/parser/workbook-revisions-source.ts'
import { createBlankWorkbook, createCell, defaultCellStyle } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { applyWorkbookRevision } from '../src/api/workbook-revision-commands.ts'
import { workbookReviewRows, workbookRevisionLocation } from '../src/features/sheet-protection/workbook-revision-review.ts'
import { planWorkbookAxisStructureCommand } from '../src/features/sheet-workbench/sheet-axis-structure-command.ts'
import { setSheetCellStyleProperties } from '../src/features/sheet-workbench/sheet-style-inheritance.ts'

test('native revision bindings use model sheet identity, independent of tab order', () => {
  const source = {
    version: 1,
    sheets: [
      { sheetKey: 'First', nativeId: 37 },
      { sheetKey: 'Other', nativeId: 4 },
    ],
    logs: [{ relationshipId: 'session', xml: '<revisions/>' }],
  }
  const first = { id: 'model-a', name: 'First' }
  const other = { id: 'model-b', name: 'Other' }
  const bound = bindImportedWorkbookRevisions(source, [other, first], style => style)
  first.name = 'Renamed'

  assert.deepEqual(bound.sheets, [
    { sheetKey: 'model-a', nativeId: 37 },
    { sheetKey: 'model-b', nativeId: 4 },
  ])
  assert.deepEqual(bound.logs, source.logs)
  assert.equal(source.sheets[0].sheetKey, 'First')
})

test('a rejection restores typed content and records the decision on the same detached candidate', () => {
  const workbook = createBlankWorkbook(), sheet = workbook.sheets[0]
  sheet.cells['0:0'] = createCell(0, 0, 13)
  workbook.metadata = { nativeWorkbookRevisions: { version: 1, sheets: [{ sheetKey: sheet.id, nativeId: 4 }],
    entries: [{ logId: 'session', revisionId: 1, nativeSheetId: 4, address: 'A1', kind: 'rcc',
      before: { value: '=literal', dataType: 'string' }, after: { value: 13, dataType: 'number' },
      author: 'Other', dateTime: '2025-02-01T11:30:00Z', canReject: true }],
  } }
  const read = { canView: () => true, canEdit: () => true }
  const [entry] = workbookReviewRows(workbook, read)
  assert.equal(entry.canReject, true)
  assert.deepEqual(workbookReviewRows(workbook, { ...read, canView: () => false }), [])
  const candidate = cloneModel(workbook)
  applyWorkbookRevision(candidate, workbook, entry, 'reject', 'Reviewer', 'zh-CN')
  assert.equal(candidate.sheets[0].cells['0:0'].value, '=literal')
  assert.equal(candidate.sheets[0].cells['0:0'].formula, null)
  assert.equal(workbook.sheets[0].cells['0:0'].value, 13)
  assert.equal(workbookReviewRows(candidate, read)[0].reviewed, 'reject')
  workbook.nativeProtection = { version: 1, flags: { revisions: true } }
  assert.equal(workbookReviewRows(workbook, read)[0].canAccept, false)
  assert.equal(workbookReviewRows(workbook, read)[0].canReject, false)
  delete workbook.nativeProtection
  sheet.cells['0:0'].value = 14
  assert.equal(workbookReviewRows(workbook, read)[0].canReject, false)
})

test('rejecting a sheet rename restores the earlier name and rebases dependent formulas', () => {
  const workbook = createBlankWorkbook(), sheet = workbook.sheets[0]
  sheet.name = 'Renamed'
  const consumer = { ...cloneModel(sheet), id: 'consumer', name: 'Consumer' }
  consumer.cells['0:0'] = { ...createCell(0, 0, null), formula: '=Renamed!A1' }
  workbook.sheets.push(consumer)
  workbook.metadata = { nativeWorkbookRevisions: { version: 1, sheets: [{ sheetKey: sheet.id, nativeId: 37 }],
    entries: [{ logId: 'session', revisionId: 7, nativeSheetId: 37, kind: 'rsnm',
      sheetRename: { previousName: 'Before', currentName: 'Renamed' }, author: 'Other',
      dateTime: '2025-02-01T11:30:00Z', canReject: true }],
  } }
  const access = { canView: () => true, canEdit: () => true }
  const [entry] = workbookReviewRows(workbook, access)
  assert.equal(entry.canReject, true)
  const candidate = cloneModel(workbook)
  applyWorkbookRevision(candidate, workbook, entry, 'reject', 'Reviewer', 'zh-CN')
  assert.equal(candidate.sheets[0].name, 'Before')
  assert.match(candidate.sheets[1].cells['0:0'].formula, /^='?Before'?!A1$/)
  assert.equal(workbookReviewRows(candidate, access)[0].reviewed, 'reject')
  workbook.nativeProtection = { version: 1, flags: { structure: true } }
  assert.equal(workbookReviewRows(workbook, access)[0].canReject, false)
})

test('a cell format revision is reversible only while its authored format still matches', () => {
  const workbook = createBlankWorkbook(), sheet = workbook.sheets[0]
  const before = { ...defaultCellStyle(), numberFormat: '0.000' }
  const after = { ...defaultCellStyle(), numberFormat: '0.0%' }
  sheet.cells['0:0'] = createCell(0, 0, 0.25)
  setSheetCellStyleProperties(sheet.cells['0:0'], after)
  const value = { value: 0.25, dataType: 'number' }
  workbook.metadata = { nativeWorkbookRevisions: { version: 1, sheets: [{ sheetKey: sheet.id, nativeId: 4 }],
    restoredStyles: { 1: before, 2: after }, entries: [{ logId: 'session', revisionId: 3, nativeSheetId: 4, address: 'A1',
      kind: 'rcc', author: 'Author', dateTime: '', before: value, after: value, cellStyles: { before: 1, after: 2 }, canReject: true }],
  } }
  const access = { canView: () => true, canEdit: () => true }
  const [entry] = workbookReviewRows(workbook, access)
  assert.equal(entry.canReject, true)
  const candidate = cloneModel(workbook)
  applyWorkbookRevision(candidate, workbook, entry, 'reject', 'Reviewer', 'zh-CN')
  assert.equal(candidate.sheets[0].cells['0:0'].value, 0.25)
  assert.equal(candidate.sheets[0].cells['0:0'].style.numberFormat, '0.000')
  assert.equal(workbookReviewRows(candidate, access)[0].reviewed, 'reject')
  sheet.nativeProtection = { version: 1, flags: { sheet: true, formatCells: true } }
  assert.equal(workbookReviewRows(workbook, access)[0].canReject, false)
  delete sheet.nativeProtection
  setSheetCellStyleProperties(sheet.cells['0:0'], { numberFormat: '0.00' })
  assert.equal(workbookReviewRows(workbook, access)[0].canReject, false)
})

test('structural review restores deleted rows and relocates older cell references', () => {
  const workbook = createBlankWorkbook(), sheet = workbook.sheets[0]
  sheet.cells['2:2'] = createCell(2, 2, 9)
  const row = revision => ({ logId: 'latest', nativeSheetId: 4, author: 'Other', dateTime: '', canReject: true, ...revision })
  workbook.metadata = { nativeWorkbookRevisions: { version: 1, sheets: [{ sheetKey: sheet.id, nativeId: 4 }],
    restoredStyles: { 8: { numberFormat: '0.000', font: { bold: true } } }, entries: [
    row({ revisionId: 1, kind: 'rcc', address: 'C4', currentAddress: 'C3', before: { value: 3, dataType: 'number' }, after: { value: 9, dataType: 'number' } }),
    row({ revisionId: 2, kind: 'rrc', address: 'A2:XFD2', rowColumn: { action: 'deleteRow', start: 1, end: 1,
      currentInterval: { start: 1, end: 1 }, removedCells: [
        { row: 1, column: 0, cell: { value: 'old row', dataType: 'string' } },
        { row: 1, column: 1, styleId: 8, cell: { value: 12.5, formula: '=SUM(B1,B4)', dataType: 'number' } },
      ] } }),
  ] } }
  const read = { canView: () => true, canEdit: () => true }
  const [deletion, cell] = workbookReviewRows(workbook, read)
  assert.equal(cell.liveRange.startRow, 2)
  assert.equal(deletion.canReject, true)
  const shifted = planWorkbookAxisStructureCommand(workbook, sheet.id, [{ axis: 'row', kind: 'insert', start: 0, count: 1 }]).workbook
  assert.equal(workbookReviewRows(shifted, read)[1].liveRange.startRow, 3)
  const candidate = cloneModel(workbook)
  const duplicate = cloneModel(deletion)
  duplicate.rowColumn.removedCells.push(cloneModel(duplicate.rowColumn.removedCells[0]))
  assert.throws(() => applyWorkbookRevision(candidate, workbook, duplicate, 'reject', 'Reviewer', 'zh-CN'), /重复坐标/)
  assert.deepEqual(candidate, workbook)
  applyWorkbookRevision(candidate, workbook, deletion, 'reject', 'Reviewer', 'zh-CN')
  assert.equal(candidate.sheets[0].cells['1:0'].value, 'old row')
  assert.equal(candidate.sheets[0].cells['1:1'].formula, '=SUM(B1,B4)')
  assert.equal(candidate.sheets[0].cells['1:1'].style.numberFormat, '0.000')
  assert.equal(candidate.sheets[0].cells['1:1'].style.font.bold, true)
  assert.equal(candidate.sheets[0].cells['3:2'].value, 9)
  assert.equal(workbookReviewRows(candidate, read)[0].reviewed, 'reject')
  assert.equal(workbook.sheets[0].cells['2:2'].value, 9)
  delete workbook.metadata.nativeWorkbookRevisions.restoredStyles[8]
  assert.equal(workbookReviewRows(workbook, read)[0].canReject, false)
  sheet.nativeProtection = { version: 1, flags: { sheet: true, insertRows: false } }
  const [protectedRow] = workbookReviewRows(workbook, read)
  assert.equal(protectedRow.canReject, false)
  assert.equal(protectedRow.rowColumn.removedCells[1].cell.formula, undefined)
})

test('rejection refuses to remove later content or change a protected range', () => {
  const workbook = createBlankWorkbook(), sheet = workbook.sheets[0]
  workbook.metadata = { nativeWorkbookRevisions: { version: 1, sheets: [{ sheetKey: sheet.id, nativeId: 4 }], entries: [
    { logId: 'latest', revisionId: 2, kind: 'rrc', nativeSheetId: 4, address: 'B1:B1048576', author: 'Other', dateTime: '',
      rowColumn: { action: 'insertCol', start: 1, end: 1 }, canReject: true },
  ] } }
  const read = { canView: () => true, canEdit: () => true }
  assert.equal(workbookReviewRows(workbook, read)[0].canReject, true)
  sheet.cells['12:1'] = createCell(12, 1, 'later edit')
  assert.equal(workbookReviewRows(workbook, read)[0].canReject, false)
  delete sheet.cells['12:1']
  const [entry] = workbookReviewRows(workbook, { ...read, canEdit: (_sheet, range) => range.endCol === 1 })
  assert.equal(entry.canAccept, true)
  assert.equal(entry.canReject, false)
})

test('a cross-sheet move uses original source permissions and carries references back in one review', () => {
  const workbook = createBlankWorkbook(), original = workbook.sheets[0]
  workbook.id ??= 'move-book'
  original.name = 'Source'
  const destination = { ...cloneModel(original), id: 'destination', name: 'Destination' }
  destination.cells['2:2'] = createCell(2, 2, 12)
  destination.cells['2:3'] = createCell(2, 3, 15)
  original.cells['8:1'] = { ...createCell(8, 1, null), formula: '=Destination!C3' }
  workbook.sheets.push(destination)
  workbook.metadata = { nativeWorkbookRevisions: { version: 1, sheets: [{ sheetKey: original.id, nativeId: 4 }, { sheetKey: destination.id, nativeId: 5 }], entries: [
    { logId: 'latest', revisionId: 2, kind: 'rm', nativeSheetId: 5, address: 'C3:D3', author: 'Other', dateTime: '', canReject: true,
      cellMove: { locationsCurrent: true, sourceNativeSheetId: 4, sourceAddress: 'A1:B1', source: { startRow: 0, endRow: 0, startCol: 0, endCol: 1 },
        destination: { startRow: 2, endRow: 2, startCol: 2, endCol: 3 } } },
  ] } }
  const read = { canView: () => true, canEdit: () => true }
  assert.deepEqual(workbookReviewRows(workbook, { ...read, canView: sheet => sheet.id !== original.id }), [])
  const [move] = workbookReviewRows(workbook, read)
  assert.equal(move.canReject, true)
  const candidate = cloneModel(workbook)
  applyWorkbookRevision(candidate, workbook, move, 'reject', 'Reviewer', 'zh-CN')
  assert.equal(candidate.sheets[0].cells['0:0'].value, 12)
  assert.equal(candidate.sheets[0].cells['0:1'].value, 15)
  assert.match(candidate.sheets[0].cells['8:1'].formula, /^=(?:'?Source'?!|)A1$/)
  assert.equal(candidate.sheets[1].cells['2:2']?.value ?? null, null)
  assert.equal(workbookReviewRows(candidate, read)[0].reviewed, 'reject')
  original.cells['0:0'] = createCell(0, 0, 'later edit')
  assert.equal(workbookReviewRows(workbook, read)[0].canReject, false)
})

test('move locations preserve both rectangles and enforce visibility, native selection and live identities', () => {
  const book = createBlankWorkbook(), from = book.sheets[0], to = { ...cloneModel(from), id: 'to', name: 'To' }
  book.sheets.push(to)
  const source = { startRow: 2, endRow: 4, startCol: 2, endCol: 3 }
  const destination = { startRow: 7, endRow: 9, startCol: 4, endCol: 5 }
  const cellMove = { locationsCurrent: true, sourceNativeSheetId: 1, sourceAddress: 'C3:D5', source, destination }
  book.metadata = { nativeWorkbookRevisions: { version: 1, sheets: [{ sheetKey: from.id, nativeId: 1 }, { sheetKey: to.id, nativeId: 2 }],
    entries: [{ logId: 'm', revisionId: 1, kind: 'rm', nativeSheetId: 2, canReject: false, cellMove }] } }
  const access = { canView: () => true, canEdit: () => false }
  const row = () => workbookReviewRows(book, access)[0]
  assert.deepEqual(workbookRevisionLocation(row(), 'source'), { sheetId: from.id, range: source })
  assert.deepEqual(workbookRevisionLocation(row()), { sheetId: to.id, range: destination })
  from.visible = false
  assert.equal(workbookRevisionLocation(row(), 'source'), undefined)
  assert.equal(row().canLocate, true)
  from.visible = true
  to.nativeProtection = { version: 1, flags: { sheet: true, selectLockedCells: true } }
  assert.equal(workbookRevisionLocation(row()), undefined)
  assert.equal(row().canLocateSource, true)
  cellMove.locationsCurrent = false
  assert.equal(workbookRevisionLocation(row(), 'source'), undefined)
  assert.equal(workbookRevisionLocation(row()), undefined)
})
test('decisions retain log identity and later non-value changes prevent rejecting an inserted row', () => {
  const book = createBlankWorkbook(), sheet = book.sheets[0]
  const source = { version: 1, sheets: [{ sheetKey: sheet.id, nativeId: 3 }],
    entries: ['a', 'b'].map(logId => ({ logId, revisionId: 2, nativeSheetId: 3, kind: 'rrc', canReject: true,
      rowColumn: { action: 'insertRow', start: 2, end: 3 } })),
    decisions: [{ logId: 'a', revisionId: 2, action: 'accept' }, { logId: 'b', revisionId: 2, action: 'reject' }] }
  book.metadata = { nativeWorkbookRevisions: source }
  const rows = () => workbookReviewRows(book, { canView: () => true, canEdit: () => true })
  assert.deepEqual(rows().map(entry => entry.reviewed), ['reject', 'accept'])
  source.decisions = []
  assert.equal(rows()[0].canReject, true)
  sheet.cells['2:0'] = createCell(2, 0, null)
  setSheetCellStyleProperties(sheet.cells['2:0'], { fill: '#c0ffee' })
  assert.equal(rows()[0].canReject, false)
  delete sheet.cells['2:0']
  sheet.mergedRanges.push({ startRow: 1, endRow: 2, startCol: 1, endCol: 2 })
  assert.equal(rows()[0].canReject, false)
  sheet.mergedRanges = []
  sheet.nativeProtection = { version: 1, flags: { sheet: true, deleteRows: false } }
  assert.equal(rows()[0].canReject, false)
})

test('a split move destination leaves an independently projected source, never a partial restore', () => {
  const book = createBlankWorkbook(), from = book.sheets[0], to = { ...cloneModel(from), id: 'dest' }
  book.sheets.push(to)
  const source = { startRow: 1, endRow: 2, startCol: 1, endCol: 2 }
  const destination = { startRow: 4, endRow: 5, startCol: 4, endCol: 5 }
  to.metadata = { officeAxisIdentity: { version: 1, row: [{ origin: 'original', first: 0, length: 5 },
    { origin: 'new', first: 0, length: 1 }, { origin: 'original', first: 5, length: 10 }] } }
  book.metadata = { nativeWorkbookRevisions: { version: 1, sheets: [{ sheetKey: from.id, nativeId: 1 }, { sheetKey: to.id, nativeId: 2 }],
    entries: [{ logId: 'm', revisionId: 1, kind: 'rm', nativeSheetId: 2, canReject: true,
      cellMove: { locationsCurrent: true, sourceNativeSheetId: 1, sourceAddress: 'B2:C3', source, destination } }] } }
  const rows = (canView = () => true) => workbookReviewRows(book, { canView, canEdit: () => true })
  const [row] = rows()
  assert.equal(row.canReject, false)
  assert.equal(row.moveTargets, undefined)
  assert.equal(workbookRevisionLocation(row), undefined)
  const location = workbookRevisionLocation(row, 'source')
  assert.deepEqual(location, { sheetId: from.id, range: source })
  location.range.endCol = 100
  assert.equal(workbookRevisionLocation(row, 'source').range.endCol, 2)
  assert.deepEqual(rows(sheet => sheet !== to), [])
})

test('rejecting inserted rows and moved cells preserves later sparse content and style references', () => {
  const book = createBlankWorkbook(), sheet = book.sheets[0]
  book.metadata = { nativeWorkbookRevisions: { version: 1, sheets: [{ sheetKey: sheet.id, nativeId: 1 }], entries: [
    { logId: 'later', revisionId: 1, kind: 'rrc', nativeSheetId: 1, canReject: true, rowColumn: { action: 'insertRow', start: 1, end: 1 } },
    { logId: 'later', revisionId: 2, kind: 'rm', nativeSheetId: 1, canReject: true, cellMove: { locationsCurrent: true, sourceNativeSheetId: 1,
      sourceAddress: 'B2', source: { startRow: 1, endRow: 1, startCol: 1, endCol: 1 }, destination: { startRow: 3, endRow: 3, startCol: 3, endCol: 3 } } },
  ] } }
  const allowed = () => workbookReviewRows(book, { canView: () => true, canEdit: () => true }).map(row => row.canReject)
  assert.deepEqual(allowed(), [true, true])
  for (const patch of [{ authoredStyleReference: 'catalog' }, { clearedStyleProperties: ['fill'] }, { sparkline: { type: 'line' } },
    { metadata: { formulaSpillOwner: 'B1' } }, { metadata: { nativeFormula: { type: 'array' } } }]) {
    sheet.cells['1:1'] = { ...createCell(1, 1, null), ...patch }
    assert.deepEqual(allowed(), [false, false])
  }
})

test('native style comparisons ignore object property order and never print native metadata', () => {
  const base = { ...defaultCellStyle(), border: { left: { color: 'red', style: 'thin' } } }
  assert.equal(revisionStyleMatches(base, { ...base, border: { left: { style: 'thin', color: 'red' } } }), true)
  assert.equal(revisionStyleMatches(base, { ...base, wrapStrategy: 'overflow' }), true)
  assert.equal(revisionStyleMatches(base, { ...base, wrapStrategy: 'clip' }), false)
  assert.equal(revisionStyleMatches(base, { ...base, protection: { locked: false } }), false)
  const changes = revisionStyleChanges({ ...base, metadata: { opaque: 'private' }, numberFormat: '0.00' },
    { ...base, metadata: { opaque: 'different' }, numberFormat: '0.0%' })
  assert.deepEqual(changes, [{ property: 'numberFormat', before: '0.00', after: '0.0%' }])
})

test('review projects only changed edges, diagonal strokes and fill fields, omitting native subobjects', () => {
  const first = { border: { left: { style: 'thin', color: 'red' }, diagonalUp: { style: 'double' } },
    patternFill: { pattern: 'darkGrid', foreground: '#FFFF00', background: '#000000' } }
  const second = { border: { left: { style: 'thin', color: 'blue', metadata: { raw: 'private' } } },
    patternFill: { ...first.patternFill, foreground: '#112233' } }
  assert.deepEqual(revisionStyleChanges(first, second), [
    { property: 'patternFill.foreground', before: '#FFFF00', after: '#112233' },
    { property: 'border.left.color', before: 'red', after: 'blue' },
    { property: 'border.diagonalUp.style', before: 'double', after: '无' },
  ])
  assert.deepEqual(revisionStyleChanges(second, second), [])
  assert.equal(JSON.stringify(revisionStyleChanges({}, { border: { raw: 'private' } })).includes('private'), false)
})


test('review rejects no partial sparse array, keeps the decision available after a shrink', () => {
  const workbook = createBlankWorkbook(), sheet = workbook.sheets[0]
  const read = { canView: () => true, canEdit: () => true }
  sheet.cells['0:0'] = { ...createCell(0, 0, 1), formula: '=SEQUENCE(3)', metadata: { formulaSpill: { version: 1, rows: 3, columns: 1 } } }
  workbook.metadata = { nativeWorkbookRevisions: { version: 1, sheets: [{ sheetKey: sheet.id, nativeId: 1 }], entries: [
    { logId: 'session', revisionId: 1, kind: 'rcc', nativeSheetId: 1, address: 'A3', canReject: true,
      before: { value: 3, dataType: 'number' }, after: { value: null, dataType: 'blank' } },
    { logId: 'session', revisionId: 2, kind: 'rrc', nativeSheetId: 1, rowColumn: { action: 'insertRow', start: 2, end: 2 }, canReject: true },
  ] } }
  const rows = workbookReviewRows(workbook, read)
  assert.deepEqual(rows.map(row => [row.canAccept, row.canReject]), [[true, false], [true, false]])
  sheet.cells['0:0'].metadata.formulaSpill.rows = 2
  assert.deepEqual(workbookReviewRows(workbook, read).map(row => row.canReject), [true, true])
})

test('a revision with a lost sheet binding only reveals cached values, including deleted formulas', () => {
  const workbook = createBlankWorkbook(), cell = { formula: '=A1', value: 2, dataType: 'number' }
  workbook.metadata = { nativeWorkbookRevisions: { version: 1, sheets: [], entries: [
    { logId: 'missing', revisionId: 1, nativeSheetId: 8, kind: 'rrc', canReject: true, rowColumn: {
      action: 'deleteRow', start: 1, end: 1, removedCells: [{ row: 1, column: 0, cell }] } },
  ] } }
  const [row] = workbookReviewRows(workbook, { canView: () => true, canEdit: () => true })
  assert.equal(row.canReject, false)
  assert.deepEqual(row.rowColumn.removedCells[0].cell, { value: 2, dataType: 'number' })
  assert.equal(cell.formula, '=A1')
})

test('same-sheet revision return moves a complete array out of the overlap but cannot split one or overwrite sparse output', () => {
  const workbook = createBlankWorkbook(), sheet = workbook.sheets[0]
  workbook.id = 'revision-overlap'
  const range = (startCol, endCol) => ({ startCol, endCol, startRow: 0, endRow: 0 })
  const cellMove = { locationsCurrent: true, sourceNativeSheetId: 1, sourceAddress: 'B1:D1', source: range(1, 3), destination: range(2, 4) }
  workbook.metadata = { nativeWorkbookRevisions: { version: 1, sheets: [{ sheetKey: sheet.id, nativeId: 1 }], entries: [
    { logId: 'm', revisionId: 1, kind: 'rm', nativeSheetId: 1, canReject: true, cellMove },
  ] } }
  const read = () => workbookReviewRows(workbook, { canView: () => true, canEdit: () => true })[0]
  const anchor = (column, columns) => ({ ...createCell(0, column, 1), formula: `=SEQUENCE(1,${columns})`,
    metadata: { formulaSpill: { version: 1, rows: 1, columns } } })
  sheet.cells['0:2'] = anchor(2, 2)
  assert.equal(read().canReject, true)
  const candidate = cloneModel(workbook)
  applyWorkbookRevision(candidate, workbook, read(), 'reject', 'Reviewer', 'zh-CN')
  assert.equal(candidate.sheets[0].cells['0:1'].formula, '=SEQUENCE(1,2)')
  sheet.cells['0:2'] = anchor(2, 4)
  assert.equal(read().canReject, false)
  sheet.cells['0:2'] = anchor(2, 2)
  sheet.cells['0:0'] = anchor(0, 2)
  assert.equal(read().canReject, false)
})

test('lost and shifted axis intervals never restore deleted cells at their former coordinates', () => {
  const book = createBlankWorkbook(), sheet = book.sheets[0]
  const rowColumn = { action: 'deleteRow', start: 3, end: 4, currentInterval: null,
    removedCells: [{ row: 3, column: 0, cell: { value: 'original row', dataType: 'string' } }] }
  book.metadata = { nativeWorkbookRevisions: { version: 1, sheets: [{ sheetKey: sheet.id, nativeId: 1 }], entries: [
    { logId: 'a', revisionId: 2, kind: 'rrc', nativeSheetId: 1, canReject: true, rowColumn },
  ] } }
  const read = () => workbookReviewRows(book, { canView: () => true, canEdit: () => true })[0]
  assert.equal(read().canLocate, false)
  assert.equal(read().canReject, false)
  rowColumn.currentInterval = { start: 6, end: 6 }
  assert.equal(read().liveRange.startRow, 6)
  assert.equal(read().canReject, false)
  rowColumn.currentInterval = { start: 3, end: 3 }
  assert.equal(read().canReject, true)
})


for (const action of ['deleteRow', 'deleteCol']) test(`revision ${action} can restore at an array boundary but not inside or beyond the grid`, () => {
  const book = createBlankWorkbook(), sheet = book.sheets[0]
  const rowColumn = { action, start: 2, end: 2 }
  book.metadata = { nativeWorkbookRevisions: { version: 1, sheets: [{ sheetKey: sheet.id, nativeId: 1 }], entries: [
    { logId: 'a', revisionId: 1, kind: 'rrc', nativeSheetId: 1, canReject: true, rowColumn },
  ] } }
  const read = () => workbookReviewRows(book, { canView: () => true, canEdit: () => true })[0]
  const formula = '=SEQUENCE(2,2)'
  const at = (row, col) => ({ ...createCell(row, col, 1), formula,
    metadata: { unresolvedNativeFormula: { type: 'array', formula, footprint: { rows: 2, columns: 2 } } } })
  sheet.cells['2:2'] = at(2, 2)
  assert.equal(read().canReject, true)
  rowColumn.start = rowColumn.end = 3
  assert.equal(read().canReject, false)
  rowColumn.start = rowColumn.end = 4
  assert.equal(read().canReject, true)
  sheet.cells['1048574:16382'] = at(1048574, 16382)
  assert.equal(read().canReject, false)
  assert.equal(read().canAccept, true)
})


for (const action of ['deleteRow', 'deleteCol']) test(`review refuses ambiguous or out-of-band ${action} payloads before dispatch`, () => {
  const book = createBlankWorkbook(), sheet = book.sheets[0]
  sheet.rowCount = sheet.columnCount = 12
  const point = (axis, cross) => ({ row: action === 'deleteRow' ? axis : cross, column: action === 'deleteRow' ? cross : axis,
    cell: { value: 'saved', dataType: 'string' } })
  const rowColumn = { action, start: 2, end: 3, removedCells: [point(2, 3), point(3, 3)] }
  book.metadata = { nativeWorkbookRevisions: { version: 1, sheets: [{ sheetKey: sheet.id, nativeId: 1 }], entries: [
    { logId: 'rows', revisionId: 3, kind: 'rrc', nativeSheetId: 1, canReject: true, rowColumn },
  ] } }
  const read = () => workbookReviewRows(book, { canView: () => true, canEdit: () => true })[0]
  assert.equal(read().canReject, true)
  for (const invalid of [point(2, 3), point(1, 0), point(4, 0), point(2.5, 0), point(2, -1), point(2, 12)]) {
    rowColumn.removedCells[1] = invalid
    const entry = read(), copy = cloneModel(book)
    assert.equal(entry.canAccept, true)
    assert.equal(entry.canReject, false)
    assert.throws(() => applyWorkbookRevision(copy, book, entry, 'reject', 'user', 'zh-CN'), /无法恢复/)
    assert.deepEqual(copy, book)
  }
})
