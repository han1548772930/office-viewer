import assert from 'node:assert/strict'
import { test } from 'vitest'
import { layerKey, sheetLayerPanel } from '../src/features/sheet-drawings/sheet-layer-panel.ts'

const entry = (kind, id, options = {}) => ({ ref: { kind, id }, label: kind, name: id, depth: 0, available: true, ...options })
const chart = entry('chart', 'shared'), group = entry('group', 'group'), first = entry('shape', 'shared', { depth: 1, description: 'First label' })
const last = entry('shape', 'last', { depth: 1, visible: false, selectable: false }), unavailable = entry('shape', 'disabled', { available: false })
const rows = [group, first, last, chart, unavailable]

test('layer order and focus use kind plus id and never enable floating chart arrangement', () => {
  const panel = sheetLayerPanel(rows, [first.ref, chart.ref], '', 'all', layerKey(chart.ref))
  assert.equal(panel.current, chart)
  assert.equal(panel.arrange, false)
  assert.equal(panel.keys.size, 2)
  assert.deepEqual(panel.sections.map(section => section.id), ['floating', 'canvas'])
  assert.equal(panel.showHeaders, true)
  assert.equal(sheetLayerPanel([chart], [], '', 'all').showHeaders, true)
})

test('filter and search leave the bulk scope and sibling boundaries intact', () => {
  const filtered = sheetLayerPanel(rows, [last.ref], '  FIRST label  ', 'all')
  assert.equal(filtered.showHeaders, false)
  assert.deepEqual(filtered.sections[0].rows, [first])
  assert.equal(filtered.current, last)
  assert.equal(filtered.backward, false)
  assert.equal(filtered.forward, true)
  assert.deepEqual(filtered.enabled, [group, first, last, chart])
  for (const mode of ['locked', 'hidden']) {
    const result = sheetLayerPanel(rows, [first.ref], '', mode)
    assert.deepEqual(result.sections[0].rows, [last])
    assert.equal(result.forward, false)
    assert.equal(result.backward, true)
    assert.equal(result.allLocked, false)
    assert.equal(result.allVisible, false)
  }
  assert.equal(sheetLayerPanel([last, unavailable], [], '', 'all').allLocked, true)
  assert.deepEqual(sheetLayerPanel([unavailable], [], '', 'all').enabled, [])
})
