import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, runText } from '../src/features/document/model/document-model.ts'
import { executeDocumentCommand } from '../src/features/document/commands/document-commands.ts'
import { documentStructureCommandFromMenu, documentStructuredMountedMenuItems, documentStructureContextItems } from '../src/components/document/document-structure-ribbon.ts'
import { appendDocumentContainerDecoration } from '../src/features/document/rendering/document-container-scene.ts'

function fixture(type) {
  const model = createBlankDocument(), point = { blockId: 'a', offset: 0 }
  model.blocks = ['a', 'b', 'tail'].map(id => ({ ...createParagraph(id), id }))
  let selection = { anchor: point, focus: point }
  const run = command => selection = executeDocumentCommand(model, selection, command)
  run({ id: `docs-${type}.command.insert`, blockIds: ['a', 'b'] })
  const blockId = model.blocks[0].id
  const apply = (action, input = {}) => run({ id: `docs-${type}.command.${action}`, blockId, ...input })
  return { model, blockId, apply, run }
}
function scene(container) {
  const rect = { x: 0, y: 0, width: 200, height: 100 }, commands = []
  appendDocumentContainerDecoration(commands, container, rect, rect, 1)
  return commands
}

test('reset restores inherited colors on all paragraphs and keeps customized geometry, icon and other formatting', () => {
  const { model, apply } = fixture('callout')
  const config = model.blocks[0].callout
  assert.equal(config.icon, '🎨')
  assert.deepEqual([config.iconSize, config.iconGap, config.paddingTop, config.paddingRight, config.borderRadius], [24, 16, 16, 20, 8])
  apply('update', { config: { icon: '!', paddingRight: 22, borderRadius: 13, backgroundColor: '#ff0000', borderColor: '#00ff00', borderWidth: 3, borderOpacity: 0.3, borderStyle: 'dashed' } })
  apply('set-text-color', { value: '#003344' })
  for (const child of model.blocks[0].children) assert.equal(child.runs[0].color, '#003344')
  model.blocks[0].children[0].runs[0].bold = true
  apply('reset-colors')
  const block = model.blocks[0]
  assert.deepEqual(block.callout, { ...config, icon: '!', paddingRight: 22, borderRadius: 13 })
  assert.equal(block.children[0].runs[0].bold, true)
  for (const child of block.children) assert.equal(child.runs[0].color, undefined)
  const drawing = scene({ kind: 'callout', callout: block.callout, first: true })
  assert.equal(drawing[0].fill, '#FFF8F1')
  assert.equal(drawing[1].color, 'rgba(252,217,189,1)')
  assert.equal(block.callout.backgroundColor, '')
  assert.equal(block.callout.borderColor, '')
})

test('quote rule uses the fixed theme, text and line are independently editable', () => {
  const { model, apply, blockId, run } = fixture('quote')
  const [line] = scene({ kind: 'quote' })
  assert.equal(line.width, 2)
  assert.equal(line.color, '#A8B0BD')
  apply('update-style', { lineColor: '#332211' })
  apply('update-style', { textColor: '#445566' })
  assert.equal(model.blocks[0].metadata.quoteStyle.lineColor, '#332211')
  assert.equal(model.blocks[0].children[1].runs[0].color, '#445566')
  assert.throws(() => apply('update-style'))
  assert.throws(() => run({ id: 'docs-callout.command.delete', blockId }))
  apply('unwrap')
  assert.deepEqual(model.blocks.map(b => runText(b.runs)), ['a', 'b', 'tail'])
})

for (const type of ['quote', 'callout']) test(`${type} quick toggle, destructive delete and insert below use distinct commands`, () => {
  const { model, blockId, run } = fixture(type)
  const context = { paragraphId: 'a', activeType: type, activeBlockId: blockId, disabled: false }
  const execute = item => run(documentStructureCommandFromMenu(item.commandId, item.params))
  const below = documentStructuredMountedMenuItems(context, 'quick-insert-below').find(item => item.id.endsWith(`-${type}`))
  const next = execute(below)
  assert.equal(next.focus.blockId, model.blocks[1].children[0].id)
  assert.equal(model.blocks[1].type, type)
  const remove = documentStructureContextItems({ type, blockId: model.blocks[1].id, disabled: false }).find(item => item.id === 'doc-context-structured-remove')
  execute(remove)
  assert.deepEqual(model.blocks.map(b => b.id), [blockId, 'tail'])
  const toggle = documentStructuredMountedMenuItems(context, 'quick-edit').find(item => item.activated)
  execute(toggle)
  assert.deepEqual(model.blocks.map(b => b.id), ['a', 'b', 'tail'])
  assert.throws(() => execute(toggle))
})

test('denied callout reset cannot partially clear either the configuration or a run', () => {
  const { model, apply } = fixture('callout')
  apply('update', { config: { borderColor: '#001122' } })
  apply('set-text-color', { value: '#123456' })
  model.permissionRules = [{ id: 'deny', scope: 'paragraph', targetId: 'b', action: 'edit', effect: 'deny', userIds: [] }]
  const before = JSON.stringify(model)
  assert.throws(() => apply('reset-colors'))
  assert.equal(JSON.stringify(model), before)
})
