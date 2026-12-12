import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph } from '../src/features/document/model/document-model.ts'
import { documentWorkbenchUiInput, DOCUMENT_WORKBENCH_UI_COMMANDS as UI } from '../src/api/document-workbench-ui-commands.ts'
import { resolveHeaderFooterFieldAction as action, resolveHeaderFooterFieldPlan as plan, headerFooterFieldLegacyRange } from '../src/features/document/controllers/document-header-footer-field.ts'
import { documentSegmentIdForHost } from '../src/api/document-segments.ts'
import { setDocumentTextFields } from '../src/features/document/model/document-text-fields.ts'

function fixture() {
  const model = createBlankDocument(), block = createParagraph('A😀B')
  const host = { kind: 'story', sectionId: 'first', story: 'header' }
  const point = offset => ({ blockId: block.id, offset })
  model.sectionHeaderFooters = { first: { header: 'A😀B', footer: '', firstPageHeader: '', firstPageFooter: '',
    evenPageHeader: '', evenPageFooter: '', differentFirstPage: false, differentOddEven: false, linkToPrevious: false,
    storyContent: { header: { blocks: [block], runs: structuredClone(block.runs), paragraphs: [{ startOffset: 0, endOffset: 4, style: {} }] } } } }
  return { model, block, host, selection: { anchor: point(3), focus: point(1) } }
}

test('header field commands validate the captured public segment, page and UTF-16 stream', () => {
  const { model, host, selection } = fixture()
  const input = { fieldType: 'PAGE', segmentId: documentSegmentIdForHost(model, host), segmentPage: 2,
    selection: { startOffset: 1, endOffset: 3 }, expectedDataStream: 'A😀B\r\n', automatic: false }
  const resolve = patch => action(model, host, 2, selection, { ...input, ...patch })
  assert.equal(UI.insertHeaderFooterField, 'doc.command.insert-header-footer-field')
  assert.deepEqual(documentWorkbenchUiInput(input, UI.insertHeaderFooterField), input)
  assert.deepEqual(resolve({}), { action: 'insert-field', field: 'PAGE' })
  assert.deepEqual(resolve({ fieldType: 'TIME' }), { action: 'insert-date-time', automatic: false, format: 'time' })
  assert.deepEqual(resolve({ fieldType: 'DATE', automatic: undefined }), { action: 'insert-date-time', automatic: true, format: 'short' })
  for (const patch of [{ segmentId: 'different' }, { segmentPage: 0 }, { expectedDataStream: 'changed' },
    { selection: { startOffset: 1, endOffset: 2 } }, { selection: { ...input.selection, segmentPage: 3 } }]) assert.equal(resolve(patch), undefined)
  for (const patch of [{ automatic: 0 }, { fieldType: 'IF' }, { format: 'custom' }, { segmentPage: 0.5 },
    { selection: { startOffset: 3, endOffset: 1 } }, { value: true }]) {
    assert.throws(() => documentWorkbenchUiInput({ ...input, ...patch }, UI.insertHeaderFooterField), TypeError)
  }
  assert.throws(() => documentWorkbenchUiInput(input, UI.focus), TypeError)
})

test('field insertion refuses a range that would replace locked cache text', () => {
  const { model, host, block, selection } = fixture()
  setDocumentTextFields(block, [{ id: 'locked-page', field: 'PAGE', instruction: 'PAGE', locked: true, startOffset: 1, endOffset: 3 }])
  assert.equal(action(model, host, 0, selection, { fieldType: 'NUMPAGES' }), undefined)
})

test('an explicit public range addresses another caret without moving the captured session', () => {
  const { model, host, block, selection } = fixture()
  const original = structuredClone(selection)
  const resolve = (startOffset, endOffset) => plan(model, host, 0, selection, { fieldType: 'PAGE', selection: { startOffset, endOffset } })
  const target = resolve(3, 4).selection
  assert.deepEqual(target, { anchor: { blockId: block.id, offset: 3 }, focus: { blockId: block.id, offset: 4 } })
  assert.deepEqual(headerFooterFieldLegacyRange(model, host, target), { start: 3, end: 4 })
  assert.equal(resolve(1, 3).selection, selection)
  assert.equal(resolve(2, 2), undefined)
  assert.equal(resolve(5, 5), undefined)
  assert.deepEqual(selection, original)
})

test('locked field delimiters distinguish the outside caret from a marker-only replacement', () => {
  const { model, host, block, selection } = fixture()
  setDocumentTextFields(block, [{ id: 'page', field: 'PAGE', instruction: 'PAGE', locked: true, startOffset: 1, endOffset: 3 }])
  const resolve = (startOffset, endOffset = startOffset) => plan(model, host, 0, selection, { fieldType: 'TIME', selection: { startOffset, endOffset } })
  assert.equal(resolve(1).selection.focus.offset, 1)
  assert.equal(resolve(2), undefined)
  assert.equal(resolve(4), undefined)
  assert.equal(resolve(4, 5), undefined)
  assert.equal(resolve(5).selection.focus.offset, 3)
})
