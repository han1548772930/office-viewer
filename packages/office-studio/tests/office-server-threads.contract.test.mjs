import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph } from '../src/features/document/model/document-model.ts'
import { captureOfficeServerCommentAnchor, officeServerThreads, visitOfficeServerCommentAnchor } from '../src/features/collaboration/office-server-threads.ts'

const key = value => ({ kind: 'key', value })
const id = value => ({ kind: 'id', value })
const comment = (commentId, threadId = commentId, fields = {}) => ({ commentId, threadId, unitId: 'unit', userId: 'reader',
  body: 'Fixture', anchor: null, sourceRevision: 0, createdAt: 0, updatedAt: 0, resolved: false, deleted: false, ...fields })

test('groups replies by stable thread identity, ignoring deleted replies while retaining a root tombstone if needed', () => {
  const root = comment('root', 'root', { deleted: true, createdAt: 2 })
  const earlier = comment('reply-a', 'root', { createdAt: 3 })
  const later = comment('reply-b', 'root', { createdAt: 4 })
  const threads = officeServerThreads([later, comment('visible'), root, comment('dead', 'root', { deleted: true }), earlier,
    comment('deleted-empty', 'deleted-empty', { deleted: true })])
  assert.deepEqual(threads.map(thread => thread.id), ['visible', 'root'])
  assert.deepEqual(threads[1].replies, [earlier, later])
  assert.equal(threads[1].root.deleted, true)
})

test('constructs and navigates a paragraph anchor spanning several runs in UTF-16 offsets', () => {
  const model = createBlankDocument()
  model.id = 'unit'
  const paragraph = { ...createParagraph('a😀'), id: 'paragraph' }
  paragraph.runs.push(...createParagraph('bc').runs)
  model.blocks = [paragraph]
  const expected = [key('blocks'), id('paragraph'), key('runs')]
  const selection = { anchor: { blockId: 'paragraph', offset: 4 }, focus: { blockId: 'paragraph', offset: 1 } }
  let visited
  const studio = {
    getWorkbookModel: () => undefined, getDocumentModel: () => model, getSynchronizedContent: () => model,
    getDocumentInputState: () => ({ valid: true, location: { kind: 'body', selection } }),
    setDocumentInputSelection: (unitId, selection) => { visited = { unitId, selection } },
  }
  const anchor = captureOfficeServerCommentAnchor(studio, 'unit')
  assert.deepEqual(anchor, { path: expected, start: 1, end: 4 })
  assert.equal(visitOfficeServerCommentAnchor(studio, comment('annotation', 'annotation', { anchor })), true)
  assert.deepEqual(visited.selection, { anchor: { blockId: 'paragraph', offset: 1 }, focus: { blockId: 'paragraph', offset: 4 } })
  selection.focus.offset = 2
  assert.equal(captureOfficeServerCommentAnchor(studio, 'unit'), undefined)
  assert.equal(visitOfficeServerCommentAnchor(studio, comment('bad', 'bad', { anchor: { ...anchor, start: 2 } })), false)
  const legacy = { path: [...expected, id(paragraph.runs[0].id), key('text')], start: 1, end: 3 }
  assert.equal(visitOfficeServerCommentAnchor(studio, comment('old', 'old', { anchor: legacy })), true)
  assert.equal(visited.selection.focus.offset, 3)
})

test('anchors an empty sheet coordinate and retains it when its contents are cleared', () => {
  const path = [key('sheets'), id('sheet'), key('cells'), key('2:3')]
  const cells = { '2:3': { value: 'data' } }
  const model = { kind: 'workbook', id: 'unit', sheets: [{ id: 'sheet', cells }] }
  let visited = null
  const studio = {
    getWorkbookModel: () => model, getSynchronizedContent: () => model,
    getSelection: () => ({ unitId: 'unit', sheetId: 'sheet', startRow: 2, startColumn: 3 }),
    setSelection: (unitId, sheetId, range) => { visited = { unitId, sheetId, range } },
  }
  const anchor = captureOfficeServerCommentAnchor(studio, 'unit')
  assert.deepEqual(anchor, { path })
  const item = comment('note', 'note', { anchor })
  assert.equal(visitOfficeServerCommentAnchor(studio, item), true)
  assert.deepEqual(visited, { unitId: 'unit', sheetId: 'sheet', range: { startRow: 2, endRow: 2, startColumn: 3, endColumn: 3 } })
  delete cells['2:3']
  assert.deepEqual(captureOfficeServerCommentAnchor(studio, 'unit'), anchor)
  assert.equal(visitOfficeServerCommentAnchor(studio, item), true)
  model.sheets.length = 0
  assert.equal(captureOfficeServerCommentAnchor(studio, 'unit'), undefined)
  assert.equal(visitOfficeServerCommentAnchor(studio, item), false)
})

test('captures each selected author and restores a reverse selection in document order', () => {
  const model = createBlankDocument()
  model.id = 'unit'
  model.blocks = [{ ...createParagraph('First'), id: 'one' }, { ...createParagraph('Second'), id: 'two' }]
  const selection = { anchor: { blockId: 'two', offset: 3 }, focus: { blockId: 'one', offset: 2 } }
  let visited
  const studio = {
    getWorkbookModel: () => undefined, getDocumentModel: () => model, getSynchronizedContent: () => model,
    getDocumentInputState: () => ({ valid: true, location: { kind: 'body', selection } }),
    setDocumentInputSelection: (_unitId, selected) => { visited = selected },
  }
  const anchor = captureOfficeServerCommentAnchor(studio, 'unit')
  assert.deepEqual(anchor, { path: [key('blocks'), id('one'), key('runs')], start: 2, end: 5,
    additionalRanges: [{ path: [key('blocks'), id('two'), key('runs')], start: 0, end: 3 }] })
  assert.equal(visitOfficeServerCommentAnchor(studio, comment('range', 'range', { anchor })), true)
  assert.deepEqual(visited, { anchor: selection.focus, focus: selection.anchor })
})
