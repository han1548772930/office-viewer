import assert from 'node:assert/strict'
import { test } from 'vitest'
import { defaultDocumentCalloutConfig } from '../src/features/document/model/document-structural-blocks.ts'
import { documentCalloutIconRect, documentCalloutIconHitRect } from '../src/features/document/layout/document-callout-icon.ts'
import { appendDocumentContainerDecoration } from '../src/features/document/rendering/document-container-scene.ts'

const page = { x: 0, y: 0, width: 400, height: 700 }
const fragment = { kind: 'callout', blockId: 'box', page: 1, x: 40, y: 100, width: 200, height: 80,
  first: false, last: true, calloutFirstLineOffset: 22, callout: defaultDocumentCalloutConfig() }

test('continued callout anchors to its first line at each zoom, retaining full wide glyph hit width', () => {
  assert.deepEqual(documentCalloutIconRect(fragment, 39), { x: 60, y: 119, width: 39, height: 24 })
  assert.equal(documentCalloutIconRect(fragment, 8).width, 24)
  const commands = []
  appendDocumentContainerDecoration(commands, fragment, { x: 125, y: 203, width: 400, height: 160 }, page, 2)
  const icon = commands.find(command => command.kind === 'text')
  assert.deepEqual([icon.x, icon.y, icon.font, icon.text, icon.color], [165, 241, '48px sans-serif', '🎨', '#1B1C1F'])
})

test('table and page clipping reduce icon hit bounds without moving its drawing origin', () => {
  const clipped = { ...fragment, clip: { x: 68, y: 120, width: 100, height: 15 } }
  assert.deepEqual(documentCalloutIconHitRect(clipped, 27, { ...page, width: 75 }), { x: 68, y: 120, width: 7, height: 15 })
  assert.equal(documentCalloutIconRect(clipped).x, 60)
  assert.equal(documentCalloutIconHitRect(clipped, 27, { ...page, width: 55 }), undefined)
})

test('hidden or absent icons and empty continuations have no target', () => {
  for (const change of [{ showIcon: false }, { icon: '' }, { iconSize: 0 }]) {
    assert.equal(documentCalloutIconRect({ ...fragment, callout: { ...fragment.callout, ...change } }), undefined)
  }
  assert.equal(documentCalloutIconRect({ ...fragment, calloutFirstLineOffset: undefined }), undefined)
  assert.equal(documentCalloutIconRect({ ...fragment, first: true, calloutFirstLineOffset: undefined }).y, 113)
})
