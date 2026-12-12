import { test } from 'vitest'
import assert from 'node:assert/strict'
import { arrangeDocumentPages } from '../src/features/document/layout/document-page-arrangement.ts'
import { projectDocumentPagePresentation } from '../src/features/document/layout/document-page-presentation.ts'

test('mixed page centering shifts source boundaries, code gutters and shared clips exactly once in every flow', () => {
  const rect = () => ({ page: 1, x: 30, y: 350, width: 100, height: 40 })
  const flow = () => {
    const clip = rect(), codeBlock = { gutterX: 30, gutterClip: clip }
    return { ...rect(), lines: [{ ...rect(), clip, codeBlock, glyphs: [rect()], baseline: 360, tabBars: [32] }],
      images: [], cells: [], dividers: [], tableFragments: [], sourceBreaks: [{ ...rect(), clip }], structureFragments: [{ ...rect(), clip }] }
  }
  const layout = { ...flow(), pages: [280, 180].map((width, index) => ({ x: 20, y: index * 320 + 20, width, height: 300,
    index, sections: [], content: { ...rect(), width: width - 20 } })), headings: [], columnSeparators: [],
    pageHeaderFooters: [], auxiliaryContent: [flow()], noteDecorations: [flow()] }
  arrangeDocumentPages(layout)
  const view = projectDocumentPagePresentation(layout, { pageLayoutType: 'horizontal', pageMarginLeft: 10 })
  for (const [model, expected] of [[layout, 80], [view, 310]]) {
    for (const content of [model, ...model.auxiliaryContent, ...model.noteDecorations]) {
      const line = content.lines[0]
      assert.equal(line.codeBlock.gutterX, expected)
      assert.equal(line.codeBlock.gutterClip, line.clip)
      assert.equal(line.clip.x, expected)
      assert.equal(line.glyphs[0].x, expected)
      assert.equal(line.tabBars[0], expected + 2)
      assert.equal(content.sourceBreaks[0].x, expected)
      assert.equal(content.structureFragments[0].x, expected)
      assert.equal(content.structureFragments[0].clip, line.clip)
    }
  }
})
