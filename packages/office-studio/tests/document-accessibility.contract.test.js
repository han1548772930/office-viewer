import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, createTable, createRun, textTargets } from '../src/features/document/model/document-model.ts'
import { documentModelForBlockHost } from '../src/features/document/services/document-block-host.ts'
import { createDocumentAccessibilityOwnerId, documentAccessibilityState, documentAccessibleParagraphPoint,
  documentAccessibilityAnnouncement } from '../src/features/document/accessibility/document-accessibility.ts'

const paragraph = (id, text) => ({ ...createParagraph(text), id })
const select = (blockId, offset = 0, start = offset) => ({ anchor: { blockId, offset: start }, focus: { blockId, offset } })
const permission = { documentId: 'document', userId: 'reader' }
function document(...blocks) { const model = createBlankDocument(); model.id = 'document'; model.blocks = blocks; return model }

test('active headings, selected UTF-16 text and scalar movement share the author model without mutating it', () => {
  const model = document({ ...paragraph('heading', 'A😀 title'), type: 'heading', level: 2 }), original = structuredClone(model)
  const first = documentAccessibilityState(model, model, select('heading'), { permission, page: 2 })
  assert.equal(first.heading, 2); assert.match(first.context, /第3页.*2级标题/)
  const next = documentAccessibilityState(model, model, select('heading', 3), { permission, page: 2 })
  assert.equal(documentAccessibilityAnnouncement(first, next), '😀')
  const selected = documentAccessibilityState(model, model, select('heading', 3, 1), { permission })
  assert.equal(selected.selectedText, '😀')
  assert.match(documentAccessibilityAnnouncement(next, selected), /😀/)
  assert.deepEqual(model, original)
  assert.notEqual(createDocumentAccessibilityOwnerId(), createDocumentAccessibilityOwnerId(), 'same-unit instances retain independent DOM and live-region ownership')
})

test('scoped permissions hide content immediately and paragraph navigation skips denied targets', () => {
  const model = document(paragraph('one', 'public one'), paragraph('secret', 'private text'), paragraph('three', 'public three'))
  model.permissionRules = [{ id: 'hide', scope: 'paragraph', targetId: 'secret', action: 'view', effect: 'deny', userIds: [] }]
  const view = documentAccessibilityState(model, model, select('secret'), { permission })
  assert.equal(view.restricted, true); assert.equal(view.text, ''); assert.equal(view.selectedText, undefined)
  assert.equal(documentAccessibilityAnnouncement(undefined, view).includes('private'), false)
  const targets = textTargets(model)
  assert.deepEqual(documentAccessibleParagraphPoint(model, model, targets, { blockId: 'one', offset: 5 }, -1, permission), { blockId: 'one', offset: 0 })
  assert.deepEqual(documentAccessibleParagraphPoint(model, model, targets, { blockId: 'one', offset: 0 }, 1, permission), { blockId: 'three', offset: 0 })
  assert.deepEqual(documentAccessibleParagraphPoint(model, model, targets, { blockId: 'three', offset: 0 }, -1, permission), { blockId: 'one', offset: 0 })
})

test('table announcements expose logical columns and merge extents rather than storage indices', () => {
  const table = createTable(2, 4), active = paragraph('cell', 'Merged cell')
  // Store the merged anchor first while retaining a complete logical grid.
  table.rows[0].cells = [
    { id: 'merged', blocks: [active], style: {}, columnIndex: 1, rowSpan: 2, colSpan: 2 },
    { ...table.rows[0].cells[0], columnIndex: 0, rowSpan: 2 },
    { ...table.rows[0].cells[3], columnIndex: 3, rowSpan: 2 },
  ]
  table.rows[1].cells = []
  const model = document({ ...paragraph('table', ''), type: 'table', metadata: { table } })
  const point = { blockId: 'table', row: 0, col: 0, cellBlockId: 'cell', offset: 0 }
  const state = documentAccessibilityState(model, model, { anchor: point, focus: point }, { permission })
  assert.deepEqual(state.table, { row: 1, column: 2, rows: 2, columns: 4, rowSpan: 2, colSpan: 2 })
  assert.match(state.context, /第1行第2列.*合并2行2列/)
})

test('note content uses its true host identity and entity permission', () => {
  const model = document(paragraph('body', 'Text'))
  model.footnotes = { note: { id: 'note', referenceBlockId: 'body', referenceOffset: 0,
    content: { blocks: [paragraph('note-text', 'Private footnote')] } } }
  const host = { kind: 'note', noteKind: 'footnote', noteId: 'note' }, scoped = documentModelForBlockHost(model, host)
  const state = documentAccessibilityState(model, scoped, select('note-text'), { host, permission })
  assert.match(state.context, /脚注/); assert.match(state.identity, /footnote:note/)
  model.permissionRules = [{ id: 'hide-note', scope: 'entity', targetId: 'footnote:note', action: 'view', effect: 'deny', userIds: [] }]
  assert.equal(documentAccessibilityState(model, scoped, select('note-text'), { host, permission }).text, '')
})

test('long styled paragraphs have a bounded readable window that preserves surrogate pairs', () => {
  const block = paragraph('long', '')
  block.runs = [createRun('left '.repeat(20_000)), createRun('😀'), createRun(' right'.repeat(20_000))]
  const model = document(block), state = documentAccessibilityState(model, model, select('long', 100_002), { permission })
  assert.ok(state.text.length <= 4098)
  assert.equal(state.length, 220_002)
  assert.equal(state.beforeCaret, '😀')
  assert.match(state.text, /😀/)
  assert.equal(documentAccessibilityAnnouncement(state, { ...state }), '', 'layout republication does not announce the same caret again')
})
