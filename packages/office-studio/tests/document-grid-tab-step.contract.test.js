import { documentCodeTabAdvance } from '../src/features/document/code-blocks/document-code-tabs.ts'
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph } from '../src/features/document/model/document-model.ts'
import { documentTocLayoutContext } from '../src/features/document/toc/document-toc-layout-context.ts'
import { documentParagraphTextTabs } from '../src/features/document/layout/document-paragraph-layout.ts'

test('only character grids scale default intervals, without scaling explicit stops or changing paragraph source', () => {
  const model = createBlankDocument(), block = createParagraph('a\tb')
  block.metadata.univerBodyParagraphSource = { version: 1, paragraph: { paragraphStyle: {
    defaultTabStop: 4, tabStops: [{ offset: 25, alignment: 2 }] } } }
  for (const gridType of [0, 1, 2, 3]) {
    model.metadata = { documentStyle: { gridType, charSpace: 11.5, defaultTabStop: 8 } }
    const display = documentTocLayoutContext(model)
    for (const snap of [undefined, true, false]) {
      block.style.snapToGrid = snap
      const tabs = documentParagraphTextTabs(block, display)
      assert.equal(tabs.grid.defaultStepPx, gridType > 1 && snap !== false ? 46 : 4)
      assert.equal(tabs.grid.nativeStops[0].positionPx, 25)
    }
  }
  assert.equal(block.metadata.univerBodyParagraphSource.paragraph.paragraphStyle.defaultTabStop, 4)
})


test('a missing character interval on an active grid does not restore the absolute tab interval', () => {
  const model = createBlankDocument(), block = createParagraph('a\tb')
  for (const gridType of [2, 3]) for (const charSpace of [undefined, 0]) {
    model.metadata = { documentStyle: { gridType, charSpace, defaultTabStop: 8 } }
    const display = documentTocLayoutContext(model)
    for (const toc of [undefined, { role: 'entry' }]) {
      block.metadata.documentToc = toc
      block.style.snapToGrid = true
      const { grid } = documentParagraphTextTabs(block, display)
      assert.equal(grid.defaultStepPx, 0)
      assert.equal(documentCodeTabAdvance(grid, 19, 11), 0)
      block.style.snapToGrid = false
      assert.equal(documentCodeTabAdvance(documentParagraphTextTabs(block, display).grid, 19, 11), 2)
    }
  }
})
