import assert from 'node:assert/strict'
import { test } from 'vitest'
import { documentTableKeyboardDestination as destination } from '../src/features/document/layout/document-table-interaction.ts'

function fixture() {
  const strips = [], cells = []
  for (const column of [0, 1]) for (const row of [0, 1]) {
    const frame = { tableId: 'table', page: 1, column, depth: 1, sectionId: 'first', sectionFragment: 2,
      repeatedHeader: row === 0, x: column * 100, y: row * 20, width: 80, height: 20 }
    strips.push({ ...frame, rows: [{ row, y: frame.y, height: 20 }] })
    cells.push({ ...frame, row, columnIndex: 0, cellId: `r${row}` })
  }
  const move = (row, from) => destination({ cells, tableFragments: strips }, { tableSelection: { tableId: 'table', pageAffinity: 1,
    range: { startRow: row, endRow: row, startColumn: 0, endColumn: 0 } } }, { row, column: 0 }, strips[from])
  return { strips, cells, move }
}

test('keyboard movement crosses repeated header and body strips without resetting to the first column', () => {
  const { move, cells, strips } = fixture()
  for (const [row, from, to] of [[1, 2, 3], [0, 3, 2], [0, 2, 2], [1, 3, 3]]) {
    const result = move(row, from)
    assert.equal(result.cell, cells[to]); assert.equal(result.fragment, strips[to])
  }
})

test('a clipped destination falls back to the actual visible fragment and retains no stale header key', () => {
  const { move, cells, strips } = fixture()
  cells[3].clip = { x: 100, y: 0, width: 10, height: 10 }
  const result = move(1, 2)
  assert.equal(result.cell, cells[1]); assert.equal(result.fragment, strips[1])
})

test('vertical merge uses the continuation carrying the requested logical row even if the owner remains visible', () => {
  const { cells, strips, move } = fixture()
  for (const index of [1, 3]) cells[index].rowSpan = 2
  strips[3].rows[0].row = 2
  const continued = move(2, 1)
  assert.equal(continued.cell, cells[3]); assert.equal(continued.fragment, strips[3])
  assert.equal(move(1, 3).cell, cells[1])
  strips[3].clip = { x: 100, y: 42, width: 80, height: 10 }
  assert.equal(move(2, 1), undefined)
})

test('continuations from a different story cannot substitute for an active body slice', () => {
  const { cells, strips, move } = fixture()
  cells[1].rowSpan = cells[3].rowSpan = 2
  strips[3].rows[0].row = 2
  cells[3].host = strips[3].host = { kind: 'story', story: 'footer', sectionId: 'first' }
  assert.equal(move(2, 1), undefined)
})
