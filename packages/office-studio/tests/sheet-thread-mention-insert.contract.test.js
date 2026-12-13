import assert from 'node:assert/strict'
import { test } from 'vitest'
import { sheetThreadAuthorReply, insertSheetThreadMention, sheetThreadTextOffset, sheetThreadDomMentions, sheetThreadEditMentions, sheetThreadMentionParts } from '../src/features/sheet-workbench/sheet-thread-mention-insert.ts'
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

test('deleting one of two identical mention labels keeps the selected survivor after LF normalization', () => {
  const raw = '📌\r\n@甲 @甲', tags = [tag('first', 4), tag('second', 7)]
  const dom = sheetThreadDomMentions(raw, tags)
  assert.deepEqual(dom, [tag('first', 3), tag('second', 6)])
  const edit = (start, end) => sheetThreadEditMentions('📌\n@甲 @甲', '📌\n@甲', dom, { start, end, type: 'deleteByCut' })
  assert.deepEqual(edit(3, 6), [tag('second', 3)])
  assert.deepEqual(edit(5, 8), [tag('first', 3)])
  assert.equal(edit(0, 3), undefined)
  assert.equal(tags[1].start, 7)
})
test('render overlapping and out-of-order native mentions exactly once without splitting emoji', () => {
  const raw = '📌@甲乙尾'
  const parts = sheetThreadMentionParts(raw, [tag('tail', 3), tag('first', 2), tag('broken', 1)])
  assert.equal(parts.map(part => part.text).join(''), raw)
  assert.equal(parts.filter(part => part.mention).map(part => part.text).join(''), '@甲乙')
})

test('reply targets the selected author GUID and ignores stale messages and changed identities', () => {
  const a = { id: 'one', userId: 'owner', displayName: '甲😀', providerId: 'Local' }
  const b = { ...a, id: 'two', userId: 'guest' }
  const thread = { root: { id: 'root', author: a }, replies: [{ id: 'child', author: b }], resolved: false }
  const draft = sheetThreadAuthorReply(thread, 'child', [a, b], () => 'mention')
  assert.deepEqual(draft, { text: '@甲😀 ', caret: 5, mentions: [{ id: 'mention', person: b, start: 0, length: 4 }] })
  assert.equal(sheetThreadAuthorReply(thread, 'root', [b, a], () => 'm').mentions[0].person, a)
  for (const people of [[], [a], [{ ...b, userId: 'other' }], [{ ...b, providerId: 'remote' }]]) {
    assert.equal(sheetThreadAuthorReply(thread, 'child', people, assert.fail), undefined)
  }
  assert.equal(sheetThreadAuthorReply(thread, 'gone', [a, b], assert.fail), undefined)
  assert.equal(sheetThreadAuthorReply({ ...thread, resolved: true }, 'child', [b], assert.fail), undefined)
})
