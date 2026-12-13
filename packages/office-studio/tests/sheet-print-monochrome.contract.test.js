import assert from 'node:assert/strict'
import { afterEach, test, vi } from 'vitest'
import { monochromeSheetPrintPage } from '../src/features/sheet-print/sheet-print-monochrome.ts'

afterEach(() => vi.unstubAllGlobals())
test('ink, links, crops, opacity, duplicate sources and fallback alpha survive monochrome output', () => {
  const source = { width: 2, height: 1 }, pixels = new Uint8ClampedArray([255, 0, 0, 50, 0, 255, 0, 127])
  const context = { drawImage: vi.fn(), getImageData: () => ({ data: pixels }), putImageData: vi.fn() }
  const canvas = { getContext: () => context }
  vi.stubGlobal('document', { createElement: () => canvas })
  const text = { kind: 'text', text: 'Link', color: '#ee0066', printedRun: { text: 'Link', href: 'https://example.test' } }
  const image = { kind: 'image', source, sourceRect: { x: .1, y: .3, width: .6, height: .5 }, opacity: .3 }
  const commands = [text, image, image, { kind: 'rect', fill: '#f00', stroke: 'transparent' }]
  let allocated = 0
  const release = monochromeSheetPrintPage(commands, bytes => { allocated += bytes; return () => { allocated -= bytes } })
  assert.equal(allocated, 8); assert.deepEqual(commands[0], { ...text, color: '#000000' })
  assert.equal(commands[1].source, commands[2].source); assert.equal(commands[1].source, canvas)
  assert.equal(commands[1].opacity, .3); assert.equal(commands[1].sourceRect, image.sourceRect)
  assert.equal(context.drawImage.mock.calls.length, 1); assert.equal(commands[3].stroke, 'transparent')
  assert.deepEqual([...pixels], [54, 54, 54, 50, 182, 182, 182, 127])
  assert.equal(image.source, source); assert.equal(text.color, '#ee0066')
  release(); release(); assert.equal(allocated, 0); assert.equal(canvas.width, 1)
})
test('partial allocation fails closed and releases already converted bitmaps', () => {
  const canvas = { getContext: () => ({ filter: 'none', drawImage() {} }) }
  vi.stubGlobal('document', { createElement: () => canvas })
  const commands = [1, 2].map(() => ({ kind: 'image', source: { width: 2, height: 2 } }))
  let allocated = 0
  assert.throws(() => monochromeSheetPrintPage(commands, bytes => {
    if (allocated) throw new Error('memory budget')
    allocated += bytes; return () => { allocated -= bytes }
  }), /memory budget/)
  assert.equal(allocated, 0); assert.equal(canvas.width, 1)
})
