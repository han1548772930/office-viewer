import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, createTable, runText } from '../src/features/document/model/document-model.ts'
import { executeDocumentCommand } from '../src/features/document/commands/document-commands.ts'
import { documentTableBlockMenuFragment } from '../src/features/document/layout/document-table-interaction.ts'
import { documentBlockDropAt, documentBlockDropBands } from '../src/features/document/controllers/document-block-drop.ts'

const paragraph = (id, text = id) => ({ ...createParagraph(text), id })
const modelWith = (...blocks) => ({ ...createBlankDocument(), blocks })
const selection = blockId => ({ anchor: { blockId, offset: 0 }, focus: { blockId, offset: 0 } })
const move = (blockId, targetBlockId, position) => ({ id: 'doc.command.move-block', blockId, targetBlockId, position })

test('moving across and out of columns preserves identity, text selection and a writable source column', () => {
  const model = modelWith(paragraph('one', 'A😀B'), paragraph('two'), paragraph('last'))
  const start = selection('one')
  executeDocumentCommand(model, start, { id: 'doc.command.wrap-column-group', columnGroupId: 'g', columnCount: 2, blockIds: ['one'] })
  const right = model.blocks[0].columns.columns[1].blocks[0].id
  const selected = executeDocumentCommand(model, start, move('one', right, 'before'))
  const [leftColumn, rightColumn] = model.blocks[0].columns.columns
  assert.deepEqual(rightColumn.blocks.map(block => block.id), ['one', right])
  assert.equal(leftColumn.blocks.length, 1)
  assert.notEqual(leftColumn.blocks[0].id, 'one')
  assert.equal(runText(leftColumn.blocks[0].runs), '')
  assert.deepEqual(selected.anchor, { blockId: 'one', offset: 0 })
  assert.deepEqual(selected.focus, { blockId: 'one', offset: 4 })
  executeDocumentCommand(model, selected, move('one', 'two', 'after'))
  assert.deepEqual(model.blocks.map(block => block.id), ['g', 'two', 'one', 'last'])
  const before = structuredClone(model)
  assert.throws(() => executeDocumentCommand(model, selected, move('g', right, 'before')))
  assert.throws(() => executeDocumentCommand(model, selected, move('one', right, 'after'), { documentId: model.id, userId: 'reader', readOnly: true }))
  assert.deepEqual(model, before)
})

test('same-container adjacency is stable and cell children cannot escape to siblings or body', () => {
  const table = createTable(1, 2)
  table.rows[0].cells[0].blocks = [paragraph('a'), paragraph('b')]
  table.rows[0].cells[1].blocks = [paragraph('c')]
  const model = modelWith({ ...paragraph('table'), type: 'table', runs: [], metadata: { table } }, paragraph('outside'))
  const point = { blockId: 'table', row: 0, col: 0, cellBlockId: 'a', offset: 0 }, range = { anchor: point, focus: point }
  const snapshot = structuredClone(model)
  for (const id of ['c', 'outside']) assert.throws(() => executeDocumentCommand(model, range, move('a', id, 'before')))
  executeDocumentCommand(model, range, move('a', 'b', 'before'))
  assert.deepEqual(model, snapshot)
  const result = executeDocumentCommand(model, range, move('a', 'b', 'after'))
  assert.equal(result.focus.cellBlockId, 'a')
  assert.equal(result.focus.offset, 1)
  assert.deepEqual(model.blocks[0].metadata.table.rows[0].cells[0].blocks.map(block => block.id), ['b', 'a'])
})

test('drop bands merge wrapped lines on a page, retain fragments, and skip repeated rows and the active source', () => {
  const model = modelWith(paragraph('start'), paragraph('middle'), paragraph('end'))
  const line = (blockId, y, page = 0) => ({ target: { blockId }, page, x: 12, width: 80, height: 10, y })
  const bands = documentBlockDropBands(model, { tableFragments: [], lines: [line('start', 0), line('middle', 20), line('middle', 30),
    { ...line('middle', 40), repeatedHeader: true }, line('end', 60), { ...line('end', 120, 1), clip: { x: 15, y: 123, width: 40, height: 7 } }] }, 'start')
  assert.equal(bands.length, 3)
  assert.equal(bands[0].height, 20)
  assert.equal(documentBlockDropAt(bands, 'start', 29), undefined)
  assert.equal(documentBlockDropAt(bands, 'start', 30).y, 40)
  assert.deepEqual(documentBlockDropAt(bands, 'start', 64).command, move('start', 'end', 'before'))
  assert.deepEqual(documentBlockDropAt(bands, 'start', 127), { command: move('start', 'end', 'after'), x: 15, y: 130, width: 40 })
})

test('moving the whole table restores the full grid, clears old physical affinity and binds the menu to a visible page fragment', () => {
  const table = createTable(2, 2)
  const model = modelWith({ ...paragraph('table'), type: 'table', runs: [], metadata: { table } }, paragraph('outside'))
  const result = executeDocumentCommand(model, selection('outside'), move('table', 'outside', 'after'))
  assert.equal(model.blocks[1].id, 'table')
  assert.equal(result.tableSelection.kind, 'table')
  assert.equal(result.tableSelection.pageAffinity, undefined)
  assert.deepEqual(result.tableSelection.range, { startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 })
  const first = { tableId: 'table', page: 0, x: 0, y: 0, width: 110, height: 80 }
  const second = { ...first, page: 1, y: 100 }, repeat = { ...second, height: 8, repeatedHeader: true }
  const viewport = { x: 0, y: 100, width: 120, height: 120 }
  assert.equal(documentTableBlockMenuFragment([first, repeat, second], result.tableSelection, viewport), second)
  assert.equal(documentTableBlockMenuFragment([first, repeat], { ...result.tableSelection, pageAffinity: 1 }, viewport), repeat)
  assert.equal(documentTableBlockMenuFragment([first, second], { ...result.tableSelection, pageAffinity: 0 }, viewport), undefined)
})
