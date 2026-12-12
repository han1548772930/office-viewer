import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createParagraph } from '../src/features/document/model/document-model.ts'
import { documentParagraphTabs } from '../src/features/document/layout/document-paragraph-tabs.ts'
import { measureDocumentParagraphLines } from '../src/features/document/layout/document-paragraph-layout.ts'
import { positionLine } from '../src/features/document/layout/document-text-layout.ts'

const measure = { measure: text => [...text].length * 8 }
function fixture() {
  const block = createParagraph('א\tבג\tדה')
  block.style.direction = 'rtl'
  block.metadata.source = { details: { officeParagraphTabs: { version: 1, direction: 'rtl', stops: [
    { alignment: 'bar', positionTwips: 450 }, { alignment: 'start', positionTwips: 1500 }, { alignment: 'end', positionTwips: 2400 },
  ] } } }
  return block
}

test('explicit RTL start and end align to opposite physical edges without reversing source offsets', () => {
  const block = fixture(), before = JSON.stringify(block)
  const raw = measureDocumentParagraphLines(block, undefined, 500, measure).lines[0]
  const line = positionLine(raw, { blockId: block.id }, 20, 10, 500, 20, 0, 'right', false)
  assert.deepEqual(line.tabBars, [490])
  assert.equal(line.glyphs[2].x + line.glyphs[2].width, 420)
  assert.equal(line.glyphs.at(-1).x, 360)
  assert.deepEqual(line.glyphs.map(glyph => glyph.offset), [0, 1, 2, 3, 4, 5, 6])
  assert.equal(JSON.stringify(block), before)
})

test('public logical stops override native positions and retain physical right and left stops', () => {
  const block = fixture(), native = block.metadata.source.details.officeParagraphTabs
  native.stops.push({ alignment: 'left', positionTwips: 3000 }, { alignment: 'right', positionTwips: 3750 })
  block.metadata.univerBodyParagraphSource = { version: 1, paragraph: { paragraphStyle: { tabStops: [
    { offset: 100, alignment: 3, leader: 5 }, { offset: 160, alignment: 1 },
  ] } } }
  const grid = documentParagraphTabs(block).grid
  assert.deepEqual(grid.nativeStops.map(stop => stop.alignment), ['left', 'right', 'left', 'right'])
  assert.equal(grid.nativeStops[0].leader, 'heavy')
  assert.deepEqual(grid.barsPx, [30])
})

test('RTL bar tabs retain the owning column origin across a narrowed text fragment', () => {
  const block = fixture()
  const raw = measureDocumentParagraphLines(block, undefined, 280, measure, undefined, undefined, 0, 0, 500, false, 0,
    { offsetPx: 10, widthPx: 310 }).lines[0]
  const line = positionLine(raw, { blockId: block.id }, 30, 0, 280, 20, 0, 'right', false)
  assert.deepEqual(line.tabBars, [300])
  assert.equal(line.glyphs[2].x + line.glyphs[2].width, 230)
})
