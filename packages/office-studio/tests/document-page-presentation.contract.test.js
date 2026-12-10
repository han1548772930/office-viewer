import assert from 'node:assert/strict'
import { test } from 'vitest'
import { projectDocumentPagePresentation } from '../src/features/document/layout/document-page-presentation.ts'
import { documentPageAtPoint, documentViewportLocation } from '../src/features/document/layout/document-viewport.ts'
import { createBlankDocument } from '../src/domain/model.ts'
import { collapsedSelection, createParagraph } from '../src/features/document/model/document-model.ts'
import { hitTestDocument, layoutDocument } from '../src/features/document/layout/document-layout.ts'
import { sceneFromDocument } from '../src/features/document/rendering/document-scene.ts'

// Deferred geometry/ownership drafts. Real rendering, input and native files
// remain in the final verification queue.
function fixture() {
  const pages = [{ index: 0, x: 128, y: 28, width: 300, height: 200 },
    { index: 1, x: 28, y: 252, width: 500, height: 160 }].map(page => ({ ...page,
    content: { x: page.x + 12, y: page.y + 12, width: page.width - 24, height: page.height - 24 },
    sections: [{ x: page.x + 12, y: page.y + 12, width: page.width - 24, height: page.height - 24,
      columns: [{ x: page.x + 12, y: page.y + 12, width: page.width - 24, height: page.height - 24 }] }] }))
  const run = { id: 'font-owner', text: 'current', fontFamily: 'Test Font' }
  const lines = pages.map((page, index) => ({ x: page.x + 16, y: page.y + 32, width: 90, height: 20,
    baseline: page.y + 47, page: index, start: 0, end: 7, target: { blockId: `paragraph-${index}` }, clip: page.content,
    tabBars: [page.x + 80], markerStyle: { x: page.x + 8, font: '12px serif', color: '#000' },
    codeBlock: { containerId: `code-${index}`, gutterX: page.x + 16, gutterClip: page.content },
    glyphs: [{ x: page.x + 16, y: page.y + 32, width: 90, height: 20, run }] }))
  const cell = { x: 144, y: 70, width: 100, height: 40, page: 0, clip: pages[0].content }
  const image = { x: 60, y: 292, width: 40, height: 30, page: 1, clip: pages[1].content,
    localGeometry: { width: 40, height: 30, matrix: { a: 1, b: 0, c: 0, d: 1, e: 5, f: 6 } } }
  const table = { x: 144, y: 70, width: 100, height: 40, page: 0, clip: pages[0].content,
    rows: [{ id: 'row', row: 0, y: 70, height: 40 }], textAnchorOffset: { x: 3, y: 4 } }
  const auxiliary = { x: 28, y: 252, width: 500, height: 160, page: 1, lines: [lines[1]], cells: [], images: [image],
    dividers: [], tableFragments: [], sourceBreaks: [{ x: 60, y: 300, width: 0, height: 0, page: 1, clip: pages[1].content }] }
  return { width: 556, height: 440, pages, lines, cells: [cell], images: [image], dividers: [], columnSeparators: [],
    tableFragments: [table], auxiliaryContent: [auxiliary], noteDecorations: [], noteLabels: new Map([['note', { label: '1' }]]),
    pageHeaderFooters: [{ x: 28, y: 252, width: 500, height: 160, page: 1, headerTop: 262, footerBottom: 402,
      headerLayoutLines: [lines[1]], footerLayoutLines: [], headerBlockLayout: auxiliary }],
    headings: [{ id: 'paragraph-1', y: 284, page: 1 }],
    pageContent: pages.map((_, index) => ({ lines: [lines[index]], cells: index === 0 ? [cell] : [], images: index === 1 ? [image] : [],
      dividers: [], columnSeparators: [] })) }
}

test('default vertical presentation uses the fixed 20px margins and retains mixed page sizes', () => {
  const source = fixture(), before = structuredClone(source), result = projectDocumentPagePresentation(source)
  assert.equal(result.pageLayoutType, 'vertical')
  assert.deepEqual(result.pages.map(({ x, y }) => ({ x, y })), [{ x: 20, y: 20 }, { x: 20, y: 240 }])
  assert.deepEqual({ width: result.width, height: result.height }, { width: 540, height: 420 })
  assert.deepEqual(result.lines.map(({ x, y, baseline }) => ({ x, y, baseline })),
    [{ x: 36, y: 52, baseline: 67 }, { x: 36, y: 272, baseline: 287 }])
  assert.deepEqual(source, before)
})

test('horizontal presentation projects content, clips, tables and stories once without cloning font or model owners', () => {
  const source = fixture(), before = structuredClone(source), result = projectDocumentPagePresentation(source, { pageLayoutType: 'horizontal' })
  assert.deepEqual(result.pages.map(({ x, y }) => ({ x, y })), [{ x: 20, y: 20 }, { x: 340, y: 20 }])
  assert.deepEqual({ width: result.width, height: result.height }, { width: 860, height: 240 })
  assert.deepEqual(result.lines.map(({ x, y, baseline }) => ({ x, y, baseline })),
    [{ x: 36, y: 52, baseline: 67 }, { x: 356, y: 52, baseline: 67 }])
  assert.equal(result.lines[1], result.pageContent[1].lines[0])
  assert.equal(result.lines[1], result.auxiliaryContent[0].lines[0])
  assert.equal(result.lines[1], result.pageHeaderFooters[0].headerLayoutLines[0])
  assert.equal(result.auxiliaryContent[0], result.pageHeaderFooters[0].headerBlockLayout)
  assert.equal(result.pages[0].content, result.lines[0].clip)
  assert.equal(result.lines[0].clip, result.cells[0].clip)
  assert.equal(result.lines[0].glyphs[0].run, source.lines[0].glyphs[0].run)
  assert.equal(result.noteLabels, source.noteLabels)
  assert.equal(result.images[0].localGeometry, source.images[0].localGeometry)
  assert.equal(result.images[0].y, 60)
  assert.equal(result.tableFragments[0].rows[0].y, 62)
  assert.equal(result.tableFragments[0].textAnchorOffset, source.tableFragments[0].textAnchorOffset)
  assert.equal(result.lines[1].codeBlock.gutterX, 356)
  assert.equal(result.lines[1].tabBars[0], 420)
  assert.equal(result.pageHeaderFooters[0].headerTop, 30)
  assert.equal(result.pageHeaderFooters[0].footerBottom, 170)
  assert.equal(result.auxiliaryContent[0].sourceBreaks[0].y, 68)
  assert.equal(result.headings[0].y, 52)
  assert.deepEqual(source, before)
})

test('page hit testing and physical viewport pages use the horizontal axis including gaps and terminal bounds', () => {
  const result = projectDocumentPagePresentation(fixture(), { pageLayoutType: 'horizontal' })
  assert.equal(documentPageAtPoint(result.pages, 370, 50)?.index, 1)
  assert.equal(documentPageAtPoint(result.pages, 330, 50), undefined)
  assert.equal(documentPageAtPoint(result.pages, 370, 190), undefined)
  const viewport = { width: 200, height: 120, scrollLeft: 260, scrollTop: 0, zoom: 100 }
  assert.equal(documentViewportLocation(result, viewport).pageIndex, 1)
  assert.equal(documentViewportLocation(result, viewport).firstVisibleBlockId, 'paragraph-1')
  assert.equal(documentViewportLocation(result, { ...viewport, width: 2, scrollLeft: 319 }).pageIndex, 0)
  assert.equal(documentViewportLocation(result, { ...viewport, width: 2, scrollLeft: 320 }).pageIndex, 1)
  assert.equal(documentViewportLocation(result, { ...viewport, width: 2, scrollLeft: 840 }).pageIndex, undefined)
})

test('custom margins and repeated projections retain physical positions without accumulating view offsets', () => {
  const source = fixture(), config = { pageLayoutType: 'horizontal', pageMarginLeft: 7, pageMarginTop: 9 }
  const first = projectDocumentPagePresentation(source, config), second = projectDocumentPagePresentation(first, config)
  assert.deepEqual(first.pages.map(({ x, y }) => ({ x, y })), [{ x: 7, y: 9 }, { x: 314, y: 9 }])
  assert.deepEqual(second, first)
  const fallback = projectDocumentPagePresentation(source, { pageMarginLeft: Number.NaN, pageMarginTop: -1 })
  assert.deepEqual(fallback.pages, projectDocumentPagePresentation(source).pages)
})

test('real paginated text renders and hits the selected horizontal page without altering the canonical document layout', () => {
  const model = createBlankDocument()
  model.page = { width: 200, height: 140, marginLeft: 12, marginRight: 12, marginTop: 12, marginBottom: 12 }
  model.blocks = [createParagraph('First'), { id: 'break', type: 'pageBreak', runs: [], metadata: {} }, createParagraph('Second')]
  const source = layoutDocument(model, { measure: text => text.length * 7 }), before = structuredClone(source)
  const result = projectDocumentPagePresentation(source, { pageLayoutType: 'horizontal' }), page = result.pages[1]
  assert.ok(page)
  const line = result.lines.find(value => value.target.blockId === model.blocks[2].id)
  assert.ok(line)
  const point = hitTestDocument(result, line.x + 2, line.y + line.height / 2)
  assert.equal(point?.blockId, model.blocks[2].id)
  const scene = sceneFromDocument(model, result, { width: 160, height: 120, scrollLeft: page.x - 10, scrollTop: 0, zoom: 100 },
    { selection: collapsedSelection({ blockId: model.blocks[0].id, offset: 0 }), images: new Map(), focused: false, caretVisible: false, composing: false })
  const text = scene.commands.filter(command => command.kind === 'text').map(command => command.text).join('')
  assert.ok(text.includes('Second'))
  assert.equal(text.includes('First'), false)
  assert.deepEqual(source, before)
})
