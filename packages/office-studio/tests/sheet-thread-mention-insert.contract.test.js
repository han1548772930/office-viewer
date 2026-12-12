import assert from 'node:assert/strict'
import { test } from 'vitest'
import { insertSheetThreadMention, sheetThreadTextOffset } from '../src/features/sheet-workbench/sheet-thread-mention-insert.ts'
import { SHEET_CELL_THREAD_TEXT_LIMIT } from '../src/domain/sheet-cell-threads.ts'

const person = { id: 'new', displayName: '甲' }
const tag = (id, start) => ({ id, person: { ...person, id }, start, length: 2 })
const insert = (text, mentions, start, end) => insertSheetThreadMention(text, mentions, start, end, person, () => 'new')

test('replacing one of three identical labels preserves the two surrounding identities', () => {
  const tags = [tag('a', 0), tag('b', 3), tag('c', 6)]
  assert.deepEqual(insert('@甲 @甲 @甲', tags, 3, 5), {
    text: '@甲 @甲 @甲', caret: 5, mentions: [tags[0], tag('new', 3), tags[2]],
  })
  assert.equal(tags[1].id, 'b')
})

test('DOM offsets with CRLF and emoji shift only the suffix and restore the LF caret', () => {
  const text = '😀\r\n尾@甲'
  const start = sheetThreadTextOffset(text, 3)
  assert.equal(start, 4)
  assert.deepEqual(insert(text, [tag('tail', 5)], start, start + 1), {
    text: '😀\r\n@甲 @甲', caret: 6, mentions: [tag('new', 4), tag('tail', 7)],
  })
  assert.deepEqual(insert('@甲', [tag('old', 0)], 1, 1).mentions, [tag('new', 2)])
})

test('invalid UTF-16 cuts, empty identity and overlong edits do not allocate ids', () => {
  for (const [start, end] of [[0, 1], [1, 2], [-1, 2], [2, 0], [0, 3], [0, 0.5]]) {
    assert.equal(insertSheetThreadMention('😀', [], start, end, person, assert.fail), undefined)
  }
  assert.equal(insertSheetThreadMention('', [], 0, 0, { ...person, id: '' }, assert.fail), undefined)
  const text = 'x'.repeat(SHEET_CELL_THREAD_TEXT_LIMIT)
  assert.equal(insertSheetThreadMention(text, [], 0, 0, person, assert.fail), undefined)
  assert.equal(insert(text, [], 0, 3).text.length, SHEET_CELL_THREAD_TEXT_LIMIT)
})
