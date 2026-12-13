import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { applySheetPublicCellBody, sheetCellImageToPublicBody } from '../src/features/sheet-images/sheet-image-public.ts'
import { removeSheetCellHyperlink, setSheetCellHyperlink } from '../src/features/sheet-workbench/sheet-hyperlink.ts'
import { sheetRichTextHyperlinks } from '../src/features/sheet-workbench/sheet-cell-rich-text-hyperlinks.ts'

function example() {
  const book = createBlankWorkbook(), sheet = book.sheets[0], cell = createCell(0, 0, 'a🌐bc')
  const ranges = [
    { rangeType: 0, rangeId: 'base', startIndex: 0, endIndex: 4, properties: { url: 'https://base.test/', vendor: 1 } },
    { rangeType: 8, startIndex: 0, endIndex: 4, extension: 7 },
    { rangeType: 0, rangeId: 'middle', startIndex: 1, endIndex: 2, properties: { url: 'https://middle.test/' } },
    { rangeType: 0, rangeId: 'top', startIndex: 1, endIndex: 2, properties: { url: 'https://top.test/', _xlsxHyperlinkTooltip: 'tip' } },
  ]
  applySheetPublicCellBody(cell, { id: 'layers', body: { dataStream: 'a🌐bc\r\n', customRanges: ranges } })
  sheet.cells['0:0'] = cell
  const current = () => sheet.cells['0:0']
  return { book, sheet, ranges, current, saved: () => sheetCellImageToPublicBody(current()).body.customRanges,
    links: () => sheetRichTextHyperlinks(current().richText, current().value).map(item => [item.id, item.display]) }
}

test('a font change preserves hidden link layers and equal-start author order', () => {
  const { current, ranges, saved, links } = example()
  current().richText[1].font = { bold: true }
  assert.deepEqual(saved(), ranges)
  assert.deepEqual(links(), [['base', 'a'], ['top', '🌐'], ['base', 'bc']])
})

test('targeted removal reveals the next layer and a stale range ID cannot delete it', () => {
  const { sheet, saved, links } = example(), span = { start: 1, end: 3, linkId: 'top' }
  removeSheetCellHyperlink(sheet, 0, 0, span)
  assert.deepEqual(links(), [['base', 'a'], ['middle', '🌐'], ['base', 'bc']])
  assert.throws(() => removeSheetCellHyperlink(sheet, 0, 0, span))
  removeSheetCellHyperlink(sheet, 0, 0, { ...span, linkId: 'middle' })
  assert.deepEqual(links(), [['base', 'a🌐bc']])
  assert.equal(saved().find(r => r.rangeId === 'base').properties.vendor, 1)
  assert.ok(saved().some(r => r.extension === 7))
})

test('renaming the top layer shifts overlapping UTF-16 ranges without replacing lower URLs', () => {
  const { book, sheet, saved, current, links } = example()
  setSheetCellHyperlink(book, sheet, 0, 0, { span: { start: 1, end: 3, linkId: 'top' }, display: 'new', target: 'https://changed.test/' })
  assert.equal(current().value, 'anewbc')
  assert.deepEqual(saved().map(r => [r.startIndex, r.endIndex]), [[0,5], [0,5], [1,3], [1,3]])
  assert.equal(saved().at(-1).properties._xlsxHyperlinkTooltip, 'tip')
  removeSheetCellHyperlink(sheet, 0, 0, { start: 1, end: 4, linkId: 'top' })
  assert.deepEqual(links(), [['base', 'a'], ['middle', 'new'], ['base', 'bc']])
})

test('unlabelled edits across layers preserve hidden ranges, run identity and extensions', () => {
  const { book, sheet, current, links, saved } = example()
  const first = current().richText[0]
  first.id = 'native-run'
  first.metadata.extension = { fontFamily: 'sample' }
  current().richText.push({ id: 'caret', text: '', metadata: { marker: 2 } })
  setSheetCellHyperlink(book, sheet, 0, 0, { span: { start: 0, end: 4 }, target: 'https://replacement.test/' })
  const id = links()[0][0]
  assert.deepEqual(links(), [[id, 'a🌐b'], ['base', 'c']])
  removeSheetCellHyperlink(sheet, 0, 0, { start: 0, end: 4, linkId: id })
  assert.deepEqual(links(), [['middle', '🌐'], ['base', 'c']])
  assert.equal(current().richText[0].id, 'native-run')
  assert.equal(current().richText[0].metadata.extension.fontFamily, 'sample')
  assert.equal(current().richText.at(-1).id, 'caret')
  assert.equal(saved().find(r => r.rangeId === 'base').properties.vendor, 1)
})

test('a repeated ID only edits the visible winner at each position', () => {
  const { sheet, current, links, saved } = example()
  const ranges = current().metadata.publicBody.body.customRanges
  ranges[2].rangeId = 'top'
  removeSheetCellHyperlink(sheet, 0, 0, { start: 1, end: 3, linkId: 'top' })
  assert.deepEqual(links(), [['base', 'a'], ['top', '🌐'], ['base', 'bc']])
  assert.equal(saved().find(r => r.rangeId === 'top').properties.url, 'https://middle.test/')
})


test('target changes preserve non-overlapping raw slots; a deleted link never lends its private data to a new one', () => {
  const { book, sheet, current, saved } = example()
  const late = { rangeType: 0, rangeId: 'late', startIndex: 3, endIndex: 4, properties: { url: 'https://late.test/' } }
  const first = { rangeType: 0, rangeId: 'first', startIndex: 0, endIndex: 0, privateFlag: 9,
    properties: { url: 'https://first.test/', privatePayload: 7, _xlsxHyperlinkTooltip: 'initial' } }
  const annotation = { rangeType: 8, startIndex: 1, endIndex: 2, bookmark: 'x' }
  applySheetPublicCellBody(current(), { body: { dataStream: 'a🌐bc\r\n', customRanges: [late, annotation, first] } })
  current().richText[0].metadata.nativeStyle = 'preserved'
  const span = { start: 0, end: 1 }
  setSheetCellHyperlink(book, sheet, 0, 0, { span, target: 'https://updated.test/' })
  assert.deepEqual(saved(), [late, annotation, { ...first, properties: { ...first.properties, url: 'https://updated.test/' } }])
  removeSheetCellHyperlink(sheet, 0, 0)
  assert.equal(current().richText[0].metadata.nativeStyle, 'preserved')
  assert.equal(current().richText[0].metadata.sheetCellBodyHyperlinkRange, undefined)
  setSheetCellHyperlink(book, sheet, 0, 0, { span, target: 'https://new.test/' })
  const fresh = saved().find(item => item.rangeType === 0)
  assert.notEqual(fresh.rangeId, 'first')
  assert.equal(fresh.privateFlag, undefined)
  assert.deepEqual(fresh.properties, { url: 'https://new.test/' })
})

test('splitting an out-of-order base cannot cover a later-start link at the new suffix boundary', () => {
  const { sheet, current, ranges, saved, links } = example()
  const tail = { rangeType: 0, rangeId: 'tail', startIndex: 4, endIndex: 4, properties: { url: 'https://tail.test/' } }
  applySheetPublicCellBody(current(), { body: { dataStream: 'a🌐bc\r\n', customRanges: [tail, ranges[3], ranges[1], ranges[0]] } })
  removeSheetCellHyperlink(sheet, 0, 0, { start: 0, end: 1, linkId: 'base' })
  assert.deepEqual(links(), [['top', '🌐'], ['base', 'b'], ['tail', 'c']])
  assert.deepEqual(saved().map(item => item.rangeId ?? item.extension), ['tail', 'base', 7, 'top'])
  removeSheetCellHyperlink(sheet, 0, 0, { start: 1, end: 3, linkId: 'top' })
  assert.deepEqual(links(), [['base', '🌐b'], ['tail', 'c']])
})
