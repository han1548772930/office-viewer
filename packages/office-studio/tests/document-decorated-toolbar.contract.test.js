import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createParagraph } from '../src/features/document/model/document-model.ts'
import { defaultDocumentCalloutConfig } from '../src/features/document/model/document-structural-blocks.ts'
import { documentDecoratedToolbar, documentDecorationAction } from '../src/components/document/document-decorated-toolbar.ts'

function toolbar(type, options = {}) {
  const block = { ...createParagraph(''), id: 'box', runs: [], children: [createParagraph('abc')], type }
  if (type === 'callout') block.callout = { ...defaultDocumentCalloutConfig(), ...options }
  return documentDecoratedToolbar(block)
}

test('callout swatches restore hidden borders and preserve previously visible widths', () => {
  const hidden = toolbar('callout', { borderWidth: 0, borderOpacity: 0 })
  assert.deepEqual(hidden.colors.map(item => item.id), ['background', 'border', 'text'])
  assert.equal(hidden.colors[0].value, '#FFF8F1')
  assert.deepEqual(documentDecorationAction(hidden, 'border', '#112233'), { id: 'docs-callout.command.update', blockId: 'box',
    config: { borderColor: '#112233', borderWidth: 1, borderOpacity: 1 } })
  const shown = toolbar('callout', { borderWidth: 4, borderStyle: 'dotted' })
  assert.deepEqual(documentDecorationAction(shown, 'border', '').config, { borderColor: '', borderWidth: 4, borderOpacity: 1 })
  assert.deepEqual(documentDecorationAction(shown, 'no-border').config, { borderWidth: 0 })
  assert.equal(documentDecorationAction(shown, 'reset').id, 'docs-callout.command.reset-colors')
  assert.equal(documentDecorationAction(shown, 'text', '').value, null)
  assert.equal(documentDecorationAction(shown, 'line', '#112233'), undefined)
})

test('quote swatches patch one property and cannot apply callout actions', () => {
  const state = toolbar('quote')
  assert.deepEqual(state.colors.map(item => item.id), ['line', 'text'])
  assert.deepEqual(documentDecorationAction(state, 'line', '#000000'), { id: 'docs-quote.command.update-style', blockId: 'box', lineColor: '#000000' })
  assert.deepEqual(documentDecorationAction(state, 'text', '#112233'), { id: 'docs-quote.command.update-style', blockId: 'box', textColor: '#112233' })
  assert.equal(documentDecorationAction(state, 'unwrap').id, 'docs-quote.command.unwrap')
  for (const action of ['reset', 'no-border', 'background', 'border']) assert.equal(documentDecorationAction(state, action, '#112233'), undefined)
  assert.equal(toolbar('code'), undefined)
})
