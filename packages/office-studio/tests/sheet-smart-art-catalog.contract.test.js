import assert from 'node:assert/strict'
import { test } from 'vitest'
import {
  applySheetSmartArtMatchingCache,
  createSheetSmartArtFromLayout,
  SHEET_SMART_ART_CATALOG,
  SHEET_SMART_ART_GALLERY,
} from '../src/features/sheet-shapes/sheet-smart-art-catalog.ts'

test.each(SHEET_SMART_ART_CATALOG)('SmartArt catalog $id creates a complete diagram with distinct presentation identities', entry => {
  const data = createSheetSmartArtFromLayout(entry.id, { idPrefix: `catalog:${entry.id}` })
  assert.equal(data.layout.id, entry.id)
  assert.equal(Object.keys(data.nodes).length, entry.defaultNodes.length)
  assert.ok(data.presentationOrder.length > 0)
  assert.equal(new Set(data.presentationOrder).size, data.presentationOrder.length)
  assert.deepEqual([...data.presentationOrder].sort(), Object.keys(data.presentationShapes).sort())
  for (const id of data.presentationOrder) {
    const shape = data.presentationShapes[id]
    assert.equal(shape.id, id)
    assert.ok(shape.geometry.width > 0 && shape.geometry.height > 0)
    for (const nodeId of shape.dataNodeIds) assert.ok(Object.hasOwn(data.nodes, nodeId))
  }
})

test('SmartArt cache resizing preserves node and text identities, authored bindings and live labels', () => {
  const data = createSheetSmartArtFromLayout(SHEET_SMART_ART_CATALOG[0].id, { idPrefix: 'retained-diagram' })
  const nodeId = data.rootNodeIds[0]
  const ids = data.presentationOrder.filter(id => data.presentationShapes[id].dataNodeIds.includes(nodeId))
  const nodeShape = ids.find(id => data.presentationShapes[id].role === 'node')
  const textShape = ids.find(id => data.presentationShapes[id].role === 'text')
  assert.ok(nodeShape && textShape)
  assert.notEqual(nodeShape, textShape)
  const binding = { formula: '=SUM(Sales[Amount])', numberFormat: '0.00', animationEnabled: true }
  data.presentationShapes[nodeShape].data.formulaBinding = binding
  data.nodes[nodeId].text.text = 'Renamed node'
  data.viewport.width *= 1.5
  data.viewport.height *= .75
  const before = structuredClone(data), next = applySheetSmartArtMatchingCache(data)
  assert.ok(next)
  assert.deepEqual(next.presentationOrder, data.presentationOrder)
  assert.deepEqual(next.presentationShapes[nodeShape].data.formulaBinding, binding)
  assert.equal(next.presentationShapes[textShape].data.text.text, 'Renamed node')
  assert.notDeepEqual(next.presentationShapes[nodeShape].geometry, data.presentationShapes[nodeShape].geometry)
  assert.deepEqual(data, before)
})


test.each(SHEET_SMART_ART_GALLERY)('SmartArt gallery $galleryId resolves a named editable layout', entry => {
  const catalog = SHEET_SMART_ART_CATALOG.find(item => item.id === entry.id)
  assert.ok(catalog?.name, `Gallery identity must resolve without dropping the entry: ${entry.sourceId}`)
  const data = createSheetSmartArtFromLayout(entry.sourceId, { idPrefix: entry.galleryId })
  assert.equal(data.layout.id, entry.id)
  assert.equal(Object.keys(data.nodes).length, catalog.defaultNodes.length)
  assert.ok(data.presentationOrder.length > 0)
  assert.equal(new Set(data.presentationOrder).size, data.presentationOrder.length)
})
