import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { applyExcelWorkbookView, toExcelWorkbookView } from '../src/services/excelViewAdapter.ts'
import { sheetHyperlinkCopyText, sheetHyperlinkHitSpan, canSetSheetHyperlink, isSheetHyperlinkShortcut, normalizeExternalSheetHyperlink, normalizeSheetHyperlinkTarget, parseSheetHyperlinkTarget, removeSheetCellHyperlink, setSheetCellHyperlink } from '../src/features/sheet-workbench/sheet-hyperlink.ts'
import { sheetRichTextHyperlinks } from '../src/features/sheet-workbench/sheet-cell-rich-text-hyperlinks.ts'
import { createSheetCellTextCommands, hitsSheetCellTextHyperlink } from '../src/rendering/spreadsheet/cell-text.ts'

test('only an unconsumed Ctrl/Command K opens the hyperlink editor', () => {
  const key = { key: 'K', ctrlKey: true, metaKey: false, shiftKey: false, altKey: false, keyCode: 75, isComposing: false, defaultPrevented: false }
  assert.ok(isSheetHyperlinkShortcut(key))
  assert.ok(isSheetHyperlinkShortcut({ ...key, ctrlKey: false, metaKey: true }))
  for (const patch of [{ shiftKey: true }, { altKey: true }, { metaKey: true }, { ctrlKey: false }, { key: 'l' },
    { isComposing: true }, { keyCode: 229 }, { defaultPrevented: true }]) {
    assert.equal(isSheetHyperlinkShortcut({ ...key, ...patch }), false)
  }
})

test('external hyperlinks accept web and mail targets and reject unsafe protocols or credentials', () => {
  assert.equal(normalizeExternalSheetHyperlink(' https://example.com/path '), 'https://example.com/path')
  assert.equal(normalizeExternalSheetHyperlink('mailto:team@example.com'), 'mailto:team@example.com')
  assert.equal(normalizeExternalSheetHyperlink('javascript:alert(1)'), undefined)
  assert.equal(normalizeExternalSheetHyperlink('https://user:secret@example.com'), undefined)
})

test('hyperlink edits preserve existing cell content unless a display label is supplied', () => {
  const model = createBlankWorkbook()
  const sheet = model.sheets[0]
  assert.ok(sheet)
  sheet.cells['0:0'] = createCell(0, 0, 'Quarter total')
  setSheetCellHyperlink(model, sheet, 0, 0, { target: 'https://example.com', display: '' })
  assert.equal(sheet.cells['0:0']?.value, 'Quarter total')
  setSheetCellHyperlink(model, sheet, 0, 0, { target: 'https://example.com', display: 'Report' })
  assert.equal(sheet.cells['0:0']?.value, 'Report')
})

test('hyperlink labels replace numeric and boolean types and remain text through view roundtrip and removal', () => {
  const model = createBlankWorkbook()
  const sheet = model.sheets[0]
  assert.ok(sheet)
  const samples = [
    { value: 42.5, dataType: 'number', display: '', expected: '42.5' },
    { value: false, dataType: 'boolean', display: '', expected: 'false' },
    { value: 7, dataType: 'number', display: '=SUM(1,2)', expected: '=SUM(1,2)' },
  ]
  for (const [row, sample] of samples.entries()) {
    sheet.cells[`${row}:0`] = { ...createCell(row, 0, sample.value), dataType: sample.dataType, cachedDataType: sample.dataType }
    setSheetCellHyperlink(model, sheet, row, 0, { target: 'https://example.com/report', display: sample.display })
    assert.equal(sheet.cells[`${row}:0`].value, sample.expected)
    assert.equal(sheet.cells[`${row}:0`].display, sample.expected)
    assert.equal(sheet.cells[`${row}:0`].formula, null)
    assert.equal(sheet.cells[`${row}:0`].dataType, 'text')
    assert.equal(sheet.cells[`${row}:0`].cachedDataType, null)
  }

  const view = toExcelWorkbookView(model)
  const restored = applyExcelWorkbookView(model, view)
  for (const [row, sample] of samples.entries()) {
    assert.equal(view.sheets[0].cells[`A${row + 1}`].dataType, 'text')
    const restoredSheet = restored.sheets[0]
    removeSheetCellHyperlink(restoredSheet, row, 0)
    assert.equal(restoredSheet.cells[`${row}:0`].hyperlink, null)
    assert.equal(restoredSheet.cells[`${row}:0`].value, sample.expected)
    assert.equal(restoredSheet.cells[`${row}:0`].formula, null)
    assert.equal(restoredSheet.cells[`${row}:0`].dataType, 'text')
    assert.equal(restoredSheet.cells[`${row}:0`].cachedDataType, null)
  }
})

test('hyperlink target obeys upstream formula and validation restrictions', () => {
  const model = createBlankWorkbook()
  const sheet = model.sheets[0]
  assert.ok(sheet)
  sheet.cells['0:0'] = { ...createCell(0, 0, '=SUM(B1:B4)'), formula: '=SUM(B1:B4)' }
  assert.equal(canSetSheetHyperlink(sheet, 0, 0, sheet.cells['0:0']?.formula), false)
  assert.throws(() => setSheetCellHyperlink(model, sheet, 0, 0, { target: 'https://example.com', display: 'Blocked' }), /公式/)
  assert.equal(sheet.cells['0:0']?.formula, '=SUM(B1:B4)')
  sheet.cells['0:0'] = createCell(0, 0, 'input')
  sheet.dataValidations = [{ id: 'list', type: 'list', ranges: [{ startRow: 0, endRow: 0, startCol: 0, endCol: 0 }], formula1: '"input"' }]
  assert.equal(canSetSheetHyperlink(sheet, 0, 0), false)
})

test('cell hyperlinks roundtrip through the normalized workbook view and preserve cell style', () => {
  const model = createBlankWorkbook()
  const sheet = model.sheets[0]
  assert.ok(sheet)
  sheet.cells['0:0'] = { ...createCell(0, 0, 'Quarter total'), authoredStyle: { font: { bold: true } },
    style: { ...createCell(0, 0).style, font: { ...createCell(0, 0).style.font, bold: true } } }
  setSheetCellHyperlink(model, sheet, 0, 0, { target: 'example.com/report', display: '' })
  const view = toExcelWorkbookView(model)
  assert.equal(view.sheets[0]?.cells.A1?.hyperlink, 'http://example.com/report')
  const restored = applyExcelWorkbookView(model, view)
  assert.equal(restored.sheets[0]?.cells['0:0']?.hyperlink, 'http://example.com/report')
  assert.equal(restored.sheets[0]?.cells['0:0']?.value, 'Quarter total')
  assert.equal(restored.sheets[0]?.cells['0:0']?.style.font.bold, true)
  view.sheets[0].cells.A1.hyperlink = null
  const removed = applyExcelWorkbookView(model, view)
  assert.equal(removed.sheets[0]?.cells['0:0']?.hyperlink, null)
  removeSheetCellHyperlink(sheet, 0, 0)
  assert.equal(sheet.cells['0:0']?.hyperlink, null)
  assert.equal(sheet.cells['0:0']?.value, 'Quarter total')
})

test('internal links validate sheet ids and cell ranges, and normalize to Univer payload syntax', () => {
  const model = createBlankWorkbook()
  const first = model.sheets[0]
  assert.ok(first)
  const target = { ...first, id: 'target-sheet', name: "Quarter's Report", cells: {} }
  model.sheets.push(target)
  const payload = normalizeSheetHyperlinkTarget("#'Quarter''s Report'!$B$2:C4", model)
  assert.equal(payload, '#gid=target-sheet&range=B2%3AC4')
  assert.deepEqual(parseSheetHyperlinkTarget(payload, model), {
    type: 'internal', sheetId: 'target-sheet', sheetName: "Quarter's Report",
    range: { startRow: 1, endRow: 3, startCol: 1, endCol: 2 },
  })
  assert.equal(normalizeSheetHyperlinkTarget('#gid=missing&range=A1', model), undefined)
  assert.equal(normalizeSheetHyperlinkTarget('#gid=target-sheet&range=XFE1', model), undefined)
  assert.equal(normalizeSheetHyperlinkTarget('#gid=target-sheet&range=B2:A1', model), undefined)
})

test('independent text-range hyperlinks split at graphemes, preserve styling, and edit or delete one link at a time', () => {
  const model = createBlankWorkbook(), sheet = model.sheets[0]
  const text = 'One 👩‍💻 two'
  sheet.cells['0:0'] = { ...createCell(0, 0, text), richText: [{ id: 'original-style', text, font: { bold: true }, vendor: 23 }] }
  const add = (start, end, target, display = '', tooltip) => setSheetCellHyperlink(model, sheet, 0, 0,
    { target, display, tooltip, span: { start, end, expectedText: sheet.cells['0:0'].value } })
  assert.throws(() => add(5, 7, 'https://example.test'), /选区/)
  add(0, 3, 'https://example.test/one', '', 'first tooltip')
  add(10, 13, 'https://example.test/two')
  const cell = () => sheet.cells['0:0']
  const links = () => sheetRichTextHyperlinks(cell().richText, cell().value)
  assert.deepEqual(links().map(link => link.display), ['One', 'two'])
  const [first, second] = links()
  add(0, 3, 'https://example.test/renamed', 'First section')
  assert.equal(links()[0].id, first.id)
  assert.equal(links()[0].tooltip, 'first tooltip')
  assert.equal(links()[1].id, second.id)
  assert.equal(cell().richText.filter(run => run.id === 'original-style').length, 1)
  assert.ok(cell().richText.every(run => run.font.bold && run.vendor === 23))
  removeSheetCellHyperlink(sheet, 0, 0, { ...links()[0], linkId: first.id })
  assert.equal(cell().value, 'First section 👩‍💻 two')
  assert.deepEqual(links().map(link => link.id), [second.id])
})

test('cell hyperlink hit testing follows rendered fragments and honors rotation and clip', () => {
  const hits = [], view = { value: 'a bc', rotation: 30,
    richText: [{ text: 'a', hyperlink: 'https://one.test' }, { text: ' ' }, { text: 'bc', hyperlink: 'https://two.test' }] }
  const rect = { x: 10, y: 10, width: 180, height: 100 }
  createSheetCellTextCommands({ cell: view, presentation: { text: view.value }, rect, clip: rect, zoom: 1,
    measure: value => value.length * 12, hyperlinkHit: hit => hits.push(hit) })
  assert.deepEqual(hits.map(hit => hit.offset), [0, 2])
  for (const hit of hits) {
    const x = hit.x + hit.cosine * 6, y = hit.y + hit.sine * 6
    assert.ok(hitsSheetCellTextHyperlink(hit, x, y))
    assert.equal(hitsSheetCellTextHyperlink({ ...hit, clip: { ...rect, width: 1 } }, x, y), false)
  }
  const gap = { x: hits[0].x + hits[0].cosine * 18, y: hits[0].y + hits[0].sine * 18 }
  assert.ok(hits.every(hit => !hitsSheetCellTextHyperlink(hit, gap.x, gap.y)))
})

test('internal hyperlink names resolve stable IDs, aliases and scoped names without freezing the target address', () => {
  const model = createBlankWorkbook(), first = model.sheets[0]
  model.id = 'same-workbook'
  first.name = 'Source'
  model.sheets.push({ ...structuredClone(first), id: 'destination', name: 'Results', cells: {} })
  model.metadata = { definedNames: [
    { id: 'report-name', name: 'Report', formulaOrRefString: 'Results!$B$2:$D$4' },
    { id: 'alias', name: 'Alias', formulaOrRefString: '=Report' },
    { id: 'bad', name: 'NotRange', formulaOrRefString: '=SUM(1,2)' },
    { id: 'cycle-one', name: 'CycleOne', formulaOrRefString: '=CycleTwo' },
    { id: 'cycle-two', name: 'CycleTwo', formulaOrRefString: '=CycleOne' },
  ] }
  assert.equal(normalizeSheetHyperlinkTarget('#rangeid=report-name', model), '#rangeid=report-name')
  assert.deepEqual(parseSheetHyperlinkTarget('#rangeid=alias', model).range, { startRow: 1, endRow: 3, startCol: 1, endCol: 3 })
  assert.equal(parseSheetHyperlinkTarget('#Report', model).definedNameId, 'Report')
  assert.equal(parseSheetHyperlinkTarget('#rangeid=bad', model), undefined)
  assert.equal(parseSheetHyperlinkTarget('#rangeid=cycle-one', model), undefined)
  model.metadata.definedNames[0].formulaOrRefString = 'Results!$C$8'
  assert.equal(parseSheetHyperlinkTarget('#rangeid=report-name', model).range.startRow, 7)
  assert.equal(normalizeSheetHyperlinkTarget(`#gid=${first.id}&range=B2&unitid=${model.id}`, model), `#gid=${first.id}&range=B2`)
})

test('cross-workbook links resolve only through an explicitly available target workbook', () => {
  const source = createBlankWorkbook(), destination = createBlankWorkbook()
  destination.id = 'other-book'; destination.sheets[0].id = 'other-sheet'
  const link = '#unitid=other-book&gid=other-sheet&range=B2'
  assert.equal(parseSheetHyperlinkTarget(link, source), undefined)
  const resolver = id => id === destination.id ? destination : undefined
  assert.equal(normalizeSheetHyperlinkTarget(link, source, resolver), '#gid=other-sheet&range=B2&unitid=other-book')
  setSheetCellHyperlink(source, source.sheets[0], 0, 0, { target: link, display: 'Other report' }, resolver)
  assert.equal(source.sheets[0].cells['0:0'].hyperlink, '#gid=other-sheet&range=B2&unitid=other-book')
})

test('copy link keeps the embedding path and query and replaces only the internal fragment', () => {
  const host = 'https://host.test/view?book=one#previous'
  assert.equal(sheetHyperlinkCopyText('#gid=tab&range=B2', host), 'https://host.test/view?book=one#gid=tab&range=B2')
  assert.equal(sheetHyperlinkCopyText('https://example.test/docs#part', host), 'https://example.test/docs#part')
  assert.equal(sheetHyperlinkCopyText('mailto:team@example.test', host), 'mailto:team@example.test')
  assert.equal(sheetHyperlinkCopyText('#gid=tab', 'bad base'), undefined)
  for (const value of ['#', 'javascript:alert(1)', 'https://user:password@host.test/']) {
    assert.equal(sheetHyperlinkCopyText(value, host), undefined)
  }
})

test('a hover inside a styled link resolves all runs of that ID and cannot remove a sibling at the same URL', () => {
  const sheet = createBlankWorkbook().sheets[0], text = 'onetwo', target = 'https://example.test/report'
  const runs = [
    { text: 'one', hyperlink: target, hyperlinkId: 'first' },
    { text: 't', hyperlink: target, hyperlinkId: 'second', bold: true },
    { text: 'wo', hyperlink: target, hyperlinkId: 'second', italic: true },
  ]
  sheet.cells['0:0'] = { ...createCell(0, 0, text), richText: runs }
  const hit = { key: 'A1', target, display: 'two', offset: 5, linkId: 'second' }
  const span = sheetHyperlinkHitSpan(hit, text, runs)
  assert.deepEqual(span, { start: 3, end: 6, linkId: 'second', expectedText: text })
  for (const patch of [{ offset: 2 }, { offset: 6 }, { offset: undefined }, { display: 'old' }, { linkId: 'first' }, { target: '#old' }]) {
    assert.equal(sheetHyperlinkHitSpan({ ...hit, ...patch }, text, runs), undefined)
  }
  assert.equal(sheetHyperlinkHitSpan(hit, 'changed', runs), undefined)
  removeSheetCellHyperlink(sheet, 0, 0, span)
  const cell = sheet.cells['0:0']
  assert.equal(cell.value, text)
  assert.deepEqual(cell.richText, [runs[0], { text: 't', bold: true }, { text: 'wo', italic: true }])
  assert.equal(sheetHyperlinkHitSpan(hit, text, cell.richText), undefined)
})

test('editing a repeated label updates only its ID and permits explicit tooltip removal', () => {
  const model = createBlankWorkbook(), sheet = model.sheets[0]
  const cell = () => sheet.cells['0:0']
  sheet.cells['0:0'] = createCell(0, 0, 'LinkLink')
  for (const start of [0, 4]) setSheetCellHyperlink(model, sheet, 0, 0, { display: 'Link', target: 'https://example.test/shared',
    tooltip: 'old', span: { start, end: start + 4 } })
  const links = () => sheetRichTextHyperlinks(cell().richText, cell().value)
  const [left, right] = links()
  const span = { start: 4, end: 8, linkId: right.id, expectedText: 'LinkLink' }
  const edit = () => setSheetCellHyperlink(model, sheet, 0, 0, { target: `#gid=${sheet.id}`, display: 'New', tooltip: '', span })
  edit()
  assert.deepEqual(links()[0], left)
  assert.equal(links()[1].id, right.id)
  assert.equal(links()[1].tooltip, undefined)
  assert.equal(cell().value, 'LinkNew')
  assert.throws(edit, /选区/)
})

test('removing a whole imported link also clears run-level copies while preserving font and metadata', () => {
  const sheet = createBlankWorkbook().sheets[0]
  sheet.cells['0:0'] = { ...createCell(0, 0, 'ab'), hyperlink: '#A2', metadata: { source: 'clipboard', hyperlinkTooltip: 'tip' },
    richText: [{ text: 'a', bold: true, hyperlink: '#A2', hyperlinkId: 'part', hyperlinkTooltip: 'tip' }, { text: 'b', hyperlink: '#A2' }] }
  removeSheetCellHyperlink(sheet, 0, 0)
  const cell = sheet.cells['0:0']
  assert.equal(cell.hyperlink, null)
  assert.deepEqual(cell.richText, [{ text: 'a', bold: true }, { text: 'b' }])
  assert.deepEqual(cell.metadata, { source: 'clipboard' })
})
