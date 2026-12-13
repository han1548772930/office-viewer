import { test } from 'vitest'
import assert from 'node:assert/strict'
import { sheetThreadPanelMark, sheetThreadPanelRows, sheetThreadTargetRow } from '../src/features/sheet-workbench/sheet-thread-panel.ts'
import { SpreadsheetGeometry } from '../src/rendering/spreadsheet/layout.ts'
import { threadPanelMarkCommands } from '../src/rendering/spreadsheet/thread-panel-mark.ts'

const message = (id, userId, providerId = 'OfficeViewer') => ({ id, author: { userId, providerId, displayName: 'Me' }, text: 'note' })
const rows = [
  { sheetId: 'a', thread: { row: 1, col: 1, root: message('root', 'other'), replies: [message('reply', 'me')], resolved: false } },
  { sheetId: 'b', thread: { row: 3, col: 2, root: message('second', 'me', 'foreign'), resolved: false } },
  { sheetId: 'b', thread: { row: 0, col: 0, root: message('third', 'me'), resolved: true } },
]
test('comment filters intersect the already authorized list without matching display names', () => {
  const filter = (scope, status) => sheetThreadPanelRows(rows, scope, status, 'b', 'me').map(row => row.thread.root.id)
  assert.deepEqual(filter('all', 'concern_me'), ['root', 'third'])
  assert.deepEqual(filter('current', 'concern_me'), ['third'])
  assert.deepEqual(filter('current', 'unsolved'), ['second'])
  assert.deepEqual(filter('all', 'resolved'), ['third'])
  assert.deepEqual(filter('all', 'all'), ['root', 'second', 'third'])
  assert.deepEqual(sheetThreadPanelRows(rows, 'current', 'concern_me', 'b', ''), rows.slice(1))
  const mentioned = { ...rows[1], thread: { ...rows[1].thread, root: {
    ...rows[1].thread.root, mentions: [{ person: message('mentioned', 'me').author, startIndex: 0, length: 2 }],
  } } }
  assert.deepEqual(sheetThreadPanelRows([mentioned], 'all', 'concern_me', 'b', 'me'), [])
})
test('a panel hover cannot mark a different sheet, a resolved thread or a revoked row', () => {
  const hover = { sheetId: 'a', rootId: 'root' }
  assert.equal(sheetThreadPanelMark(rows, 'b', hover), undefined)
  assert.equal(sheetThreadPanelMark(rows, 'a', hover, 'root'), undefined)
  assert.equal(sheetThreadPanelMark([], 'a', hover), undefined)
  assert.equal(sheetThreadPanelMark(rows, 'b', { sheetId: 'b', rootId: 'third' }), undefined)
  const geometry = new SpreadsheetGeometry({ cells: {}, merges: ['B2:C3'], rowCount: 20, columnCount: 12,
    freeze: { rows: 2, columns: 2 }, defaultColumnWidth: 80, defaultRowHeight: 20 })
  const commands = threadPanelMarkCommands(geometry, { width: 600, height: 360, scrollLeft: 0, scrollTop: 0, zoom: 1 }, sheetThreadPanelMark(rows, 'a', hover))
  assert.equal(commands.length, 4)
  assert.equal(new Set(commands.map(item => JSON.stringify(item.clip))).size, 4)
  assert.ok(commands.every(item => item.stroke === '#FFBD37' && item.strokeWidth === 1 && item.fill === 'rgba(255, 189, 55, 0.35)'))
})

test('solved cards form one section after authorized open comments and preserve order inside each section', () => {
  const mixed = [rows[2], rows[1], rows[0]]
  const filtered = sheetThreadPanelRows(mixed, 'all', 'all', 'a', 'me')
  assert.deepEqual(filtered, [rows[1], rows[0], rows[2]])
  assert.deepEqual(sheetThreadPanelRows(mixed, 'all', 'concern_me', 'b', 'me'), [rows[0], rows[2]])
  assert.equal(mixed[0], rows[2])
  const target = { sheetId: 'a', rootId: 'root' }
  assert.equal(sheetThreadTargetRow(filtered, target), rows[0])
  assert.equal(sheetThreadTargetRow(filtered, { ...target, sheetId: 'b' }), undefined)
  assert.equal(sheetThreadTargetRow(filtered, { sheetId: 'b', rootId: 'third' }), undefined)
  assert.equal(sheetThreadTargetRow([], target), undefined)
})
