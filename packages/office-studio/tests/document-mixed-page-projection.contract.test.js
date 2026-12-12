import { documentLayoutForBlockHost } from '../src/features/document/layout/document-auxiliary-layout.ts'
import { projectDocumentStoryTableViewports } from '../src/features/document/layout/document-table-viewport.ts'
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

test('story wide-table projection keeps both indexes, boundaries and the screen window aligned after page movement', () => {
  const host = { kind: 'story', story: 'header', sectionId: 'first' }
  const rect = { page: 0, x: 60, y: 40, width: 180, height: 20, tableRootId: 'wide', host }
  const lines = [{ ...rect, glyphs: [], baseline: 55, codeBlock: { gutterX: 82, gutterClip: { ...rect } } }]
  const empty = { lines: [], images: [], cells: [], dividers: [], columnSeparators: [] }
  const header = { ...empty, ...rect, lines, tableFragments: [], sourceBreaks: [{ ...rect }], structureFragments: [{ ...rect }] }
  const story = { ...rect, headerBlockLayout: header, headerLayoutLines: lines, footerLayoutLines: [], headerTop: 40, footerBottom: 180 }
  const layout = { ...empty, pages: [{ index: 0, x: 20, y: 20, width: 160, height: 200, content: rect, sections: [] }],
    pageContent: [empty], auxiliaryContent: [header], pageHeaderFooters: [story], headings: [], sourceBreaks: [{ ...rect, host: undefined }] }
  const regions = new Map([[JSON.stringify(['wide', 0, null, null, null]), { ...rect, width: 90, scrollLeft: 20 }]])
  const scrolled = projectDocumentStoryTableViewports(layout, documentLayoutForBlockHost(layout, host), host, regions)
  const view = projectDocumentPagePresentation(scrolled, { pageLayoutType: 'horizontal', pageMarginLeft: 50 })
  for (const [stage, dx] of [[scrolled, 0], [view, 30]]) {
    const content = stage.auxiliaryContent[0], page = stage.pageHeaderFooters[0], line = content.lines[0]
    assert.equal(page.headerLayoutLines[0], line)
    assert.equal(page.headerBlockLayout, content)
    assert.equal(stage.sourceBreaks[0].x, 60 + dx)
    for (const item of [line, content.sourceBreaks[0], content.structureFragments[0]]) {
      assert.equal(item.x, 40 + dx)
      assert.equal(item.clip.x, 60 + dx)
      assert.deepEqual(item.tableViewportBounds, { x: 60 + dx, width: 90 })
    }
    assert.equal(line.codeBlock.gutterX, 62 + dx)
    assert.equal(line.codeBlock.gutterClip.x, 60 + dx)
  }
  assert.equal(lines[0].codeBlock.gutterX, 82)
  assert.equal(header.sourceBreaks[0].x, 60)
})
