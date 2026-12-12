import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, runText } from '../src/features/document/model/document-model.ts'
import { executeDocumentCommand } from '../src/features/document/commands/document-commands.ts'
import { documentDecoratedBoundaryCommand } from '../src/features/document/commands/document-structure-commands.ts'

const caret = (blockId, offset = 0) => ({ anchor: { blockId, offset }, focus: { blockId, offset } })
function wrapped(blockType, texts) {
  const model = createBlankDocument()
  const ids = texts.map((_, i) => `p${i}`)
  model.blocks = ['before', ...texts, ''].map((text, i) => ({ ...createParagraph(text), id: ['before', ...ids, 'after'][i] }))
  const run = (selection, command) => executeDocumentCommand(model, selection, command)
  run(caret(ids[0]), { id: 'doc.command.wrap-structured-block', blockId: 'container', blockType, blockIds: ids })
  const del = (id, offset, direction) => run(caret(id, offset), { id: 'doc.command.delete', direction })
  return { model, run, del }
}

for (const direction of [-1, 1]) {
  test(`quote start (${direction}) detaches its first paragraph without discarding text or identity`, () => {
    const { model, del } = wrapped('quote', ['one', 'two'])
    const next = del('p0', 0, direction)
    assert.deepEqual(model.blocks.map(b => b.id), ['before', 'p0', 'container', 'after'])
    assert.equal(runText(model.blocks[1].runs), 'one')
    assert.deepEqual(model.blocks[2].children.map(b => b.id), ['p1'])
    assert.deepEqual(next.focus, caret('p0').focus)
    del('p1', 0, direction)
    assert.deepEqual(model.blocks.map(b => b.id), ['before', 'p0', 'p1', 'after'])
  })
  for (const type of ['quote', 'callout']) test(`${type} trailing empty paragraph (${direction}) returns to last text end`, () => {
    const { model, del } = wrapped(type, ['first', 'end'])
    assert.deepEqual(del('after', 0, direction).focus, caret('p1', 3).focus)
    assert.equal(model.blocks.at(-1).id, 'container')
    assert.equal(model.blocks.at(-1).children.length, 2)
  })
}

test('Enter moves only a final empty paragraph outside a quote and keeps nonempty and ranged input on normal paths', () => {
  const { model, run } = wrapped('quote', ['body', ''])
  assert.equal(documentDecoratedBoundaryCommand(model, caret('p0', 4), 'enter'), undefined)
  assert.equal(documentDecoratedBoundaryCommand(model, { anchor: caret('p0').anchor, focus: caret('p1').focus }, 'enter'), undefined)
  const next = run(caret('p1'), { id: 'doc.command.insert-text', autoFormat: 'enter', text: '\n' })
  assert.equal(next.focus.blockId, 'p1')
  assert.deepEqual(model.blocks.map(b => b.id), ['before', 'container', 'p1', 'after'])
  assert.equal(model.blocks[1].children.length, 1)
})

test('callout consumes crossing deletes but allows character deletion inside', () => {
  const { model, del } = wrapped('callout', ['body'])
  const initial = JSON.stringify(model)
  assert.equal(del('before', 6, 1).focus.offset, 6)
  assert.equal(del('p0', 0, -1).focus.blockId, 'p0')
  assert.equal(JSON.stringify(model), initial)
  del('p0', 0, 1)
  assert.equal(runText(model.blocks[1].children[0].runs), 'ody')
})

test('direct boundary calls reject stale positions and permission denial leaves the full quote intact', () => {
  const { model, run, del } = wrapped('quote', ['body'])
  assert.throws(() => run(caret('p0', 1), { id: 'docs-quote.command.cancel-empty-paragraph', blockId: 'container' }))
  model.permissionRules = [{ id: 'deny', scope: 'paragraph', targetId: 'p0', action: 'edit', effect: 'deny', userIds: [] }]
  const before = JSON.stringify(model)
  assert.throws(() => del('p0', 0, -1))
  assert.equal(JSON.stringify(model), before)
})
