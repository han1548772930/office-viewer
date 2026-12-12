import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, runText } from '../src/features/document/model/document-model.ts'
import { executeDocumentCommand } from '../src/features/document/commands/document-commands.ts'
import { documentStructureCommandFromMenu } from '../src/components/document/document-structure-ribbon.ts'

function columns() {
  const model = createBlankDocument(), block = { ...createParagraph('A'), id: 'a' }
  model.blocks = [block]
  const point = { blockId: block.id, offset: 0 }
  let selection = { anchor: point, focus: point }
  const run = command => selection = executeDocumentCommand(model, selection, command)
  run({ id: 'doc.command.wrap-column-group', columnGroupId: 'g', columnCount: 2, columnIds: ['left', 'right'], blockIds: ['a'] })
  const apply = (operation, args = {}) => run(documentStructureCommandFromMenu('doc.command.' + operation, { columnGroupId: 'g', ...args }))
  return { model, apply, run, group: () => model.blocks[0].columns }
}

test('fixed add / delete payloads move the caret inside the surviving adjacent column', () => {
  const { apply, group } = columns()
  assert.equal(group().gap, 12)
  assert.equal(group().responsive, 'stack')
  const inserted = apply('add-column', { targetColumnId: 'right', columnId: 'middle', position: 'left' })
  assert.deepEqual(group().columns.map(column => column.id), ['left', 'middle', 'right'])
  assert.equal(inserted.focus.blockId, group().columns[1].blocks[0].id)
  const after = apply('delete-column', { columnId: 'right' })
  assert.equal(after.focus.blockId, inserted.focus.blockId)
  assert.equal(after.focus.offset, 0)
  assert.throws(() => apply('delete-column', { columnId: 'middle' }))
  apply('add-column', { targetColumnId: 'left', columnId: 'new', position: 'right' })
  const following = apply('delete-column', { columnId: 'new' })
  assert.equal(following.focus.blockId, inserted.focus.blockId)
})

test('width changes require one positive ratio per column, keep text and reject mismatched counts atomically', () => {
  const { group, apply, run } = columns()
  apply('resize-column-group', { widthRatios: [2, 3] })
  assert.deepEqual(group().columns.map(column => column.widthRatio), [2, 3])
  const before = JSON.stringify(group())
  for (const widthRatios of [[1], [1, 0], [1, NaN], [1, 2, 3]]) {
    assert.throws(() => run({ id: 'doc.command.resize-column-group', columnGroupId: 'g', widthRatios }))
    assert.equal(JSON.stringify(group()), before)
  }
  assert.equal(runText(group().columns[0].blocks[0].runs), 'A')
})

test('deleting the only group restores a writable blank paragraph and legacy unwrap preserves content', () => {
  const { model, apply } = columns()
  const result = apply('delete-column-group')
  assert.equal(model.blocks.length, 1)
  assert.equal(result.focus.blockId, model.blocks[0].id)
  assert.equal(runText(model.blocks[0].runs), '')
  const kept = columns()
  kept.run({ id: 'doc.command.unwrap-structured-block', blockId: 'g' })
  assert.equal(runText(kept.model.blocks[0].runs), 'A')
})
