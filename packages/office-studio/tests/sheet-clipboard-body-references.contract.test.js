import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook } from '../src/domain/model.ts'
import { moveSheetClipboardCellReferences } from '../src/features/sheet-workbench/sheet-clipboard-references.ts'
import { createCrossWorkbookCutReferences } from '../src/features/sheet-workbench/sheet-clipboard-cross-references.ts'

const move = { sourceSheetId: 'old', sourceSheetName: 'Old', targetSheetId: 'new', targetSheetName: 'New',
  sourceRange: { startRow: 0, startCol: 0, endRow: 1, endCol: 1 }, targetRange: { startRow: 2, startCol: 3, endRow: 3, endCol: 4 } }
function fixture() {
  const book = createBlankWorkbook()
  book.id = 'origin'
  Object.assign(book.sheets[0], { id: 'old', name: 'Old' })
  book.activeSheetId = 'old'
  const url = '#gid=old&range=A1'
  const ranges = [
    { rangeType: 0, rangeId: 'whole', startIndex: 0, endIndex: 1, properties: { url, tooltip: 'tip', ext: 4 } },
    { rangeType: 0, rangeId: 'image', startIndex: 1, endIndex: 1, properties: { url: '#gid=old&range=B2' } },
    { rangeType: 0, rangeId: 'sheet', startIndex: 2, endIndex: 2, properties: { url: '#gid=old' } },
    { rangeType: 9, startIndex: 0, endIndex: 2, properties: { url } },
  ]
  const cell = { row: 0, col: 0, value: 'ab', hyperlink: '#gid=old', richText: [{ text: 'a', hyperlink: url }, { text: 'b' }],
    metadata: { publicBody: { body: { dataStream: 'a\bb\r\n', customRanges: ranges, customBlocks: [{ startIndex: 1, blockId: 'picture' }] } } } }
  return { book, cell, ranges }
}

test('cut changes every authored target including overlapped pictures and leaves worksheet-only navigation intact', () => {
  const { book, cell, ranges } = fixture()
  const copy = moveSheetClipboardCellReferences(cell, 'Old', 'New', book, move)
  const next = copy.metadata.publicBody.body.customRanges
  assert.equal(copy.hyperlink, '#gid=old')
  assert.equal(copy.richText[0].hyperlink, '#gid=new&range=D3')
  assert.deepEqual(next[0].properties, { url: '#gid=new&range=D3', tooltip: 'tip', ext: 4 })
  assert.equal(next[1].properties.url, '#gid=new&range=E4')
  assert.deepEqual(next.slice(2), ranges.slice(2))
  assert.equal(ranges[0].properties.url, '#gid=old&range=A1')
})

test('cross-workbook cut distinguishes a link to a worksheet from a link to A1 on that worksheet', () => {
  const { book, cell, ranges } = fixture()
  const target = createBlankWorkbook()
  target.id = 'destination'
  const references = createCrossWorkbookCutReferences(book, target, move, structuredClone(book), structuredClone(target), {}, {})
  const retained = structuredClone(cell)
  references.cell(cell, 'Old', true)
  assert.equal(cell.hyperlink, '#gid=old&unitid=origin')
  assert.equal(ranges[2].properties.url, cell.hyperlink)
  assert.equal(ranges[1].properties.url, '#gid=new&range=E4%3AE4')
  references.cell(retained, 'Old', false)
  assert.equal(retained.hyperlink, '#gid=old')
  assert.equal(retained.metadata.publicBody.body.customRanges[1].properties.url, '#gid=new&range=E4%3AE4&unitid=destination')
})
