import assert from 'node:assert/strict'
import { test } from 'vitest'
import { SpreadsheetGeometry } from '../../src/rendering/spreadsheet/layout.ts'
import { createSpreadsheetScene } from '../../src/rendering/spreadsheet/scene.ts'
import { sheetNoteContextLocales } from '../../src/i18n/sheets/locales/cell-notes.ts'

const geometry = new SpreadsheetGeometry({ id: 'grid', name: 'Grid', cells: {}, rowCount: 20, columnCount: 10,
  defaultColumnWidth: 80, defaultRowHeight: 24, merges: ['B2:D4'], freeze: { rows: 2, columns: 2 } })
const viewport = { width: 720, height: 360, scrollLeft: 10, scrollTop: 4, zoom: 1.5 }
const atOwner = (row, col) => row === 1 && col === 1
function render(options) {
  return createSpreadsheetScene(geometry, viewport, { activeCell: 'A1', selectedCells: [], ...options }).commands
    .filter(c => c.kind === 'polygon' && ['#FFBD37', '#112233', '#fe4b4b'].includes(c.fill))
}

test('only the visible top right of a merged owner carries the scaled note / unresolved thread marker', () => {
  const cellThreadStateAt = (r, c) => atOwner(r, c) ? 'active' : undefined
  const { x, y, width } = geometry.cellRect(1, 1, viewport), edge = x + width - viewport.scrollLeft
  for (const options of [{ cellNoteAt: atOwner }, { cellThreadStateAt }, { cellThreadStateAt, cellNoteAt: atOwner }]) {
    const markers = render(options)
    assert.equal(markers.length, 1)
    assert.equal(markers[0].fill, '#FFBD37')
    assert.deepEqual(markers[0].points, [{ x: edge - 9, y }, { x: edge, y }, { x: edge, y: y + 9 }])
  }
})

test('resolved comments release the corner and protected cells never query comment presence', () => {
  const cellThreadStateAt = (r, c) => atOwner(r, c) ? 'resolved' : undefined
  assert.deepEqual(render({ cellThreadStateAt }), [])
  assert.deepEqual(render({ cellThreadStateAt, cellThreadResolvedColor: '#112233' }).map(c => c.fill), ['#112233'])
  assert.deepEqual(render({ cellThreadStateAt, cellNoteAt: atOwner, cellNoteColor: '#112233' }).map(c => c.fill), ['#112233'])
  const validation = render({ cellThreadStateAt, validationInvalid: atOwner })
  assert.equal(validation.length, 1)
  assert.equal(validation[0].points[2].x, validation[0].points[1].x)
  assert.deepEqual(render({ canViewCell: (r, c) => !atOwner(r, c), cellNoteAt(r, c) { assert.ok(!atOwner(r, c)) },
    cellThreadStateAt(r, c) { assert.ok(!atOwner(r, c)) } }), [])
})

test('the inline and expanded note forms share the localized placeholder', () => {
  const key = 'sheets-note-ui.note.placeholder'
  assert.equal(sheetNoteContextLocales['en-US'][key], 'Type here')
  assert.equal(sheetNoteContextLocales['zh-CN'][key], '在此输入')
  assert.equal(sheetNoteContextLocales['ar-SA'][key], 'اكتب هنا')
  for (const labels of Object.values(sheetNoteContextLocales)) assert.ok(labels[key]?.trim())
})
