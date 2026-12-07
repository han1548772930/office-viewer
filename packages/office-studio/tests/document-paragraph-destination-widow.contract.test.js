import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph } from '../src/features/document/model/document-model.ts'
import { DocumentSectionFlow } from '../src/features/document/layout/document-section-flow.ts'
import { appendDocumentBlocks } from '../src/features/document/layout/document-block-layout.ts'

// Unrun implementation drafts. Destination geometry and actual Office behavior still require acceptance.
const measurer = { measure: text => [...text].length * 10 }
function paragraph(id, text = id, patch = {}) {
  const block = { ...createParagraph(text), id }
  Object.assign(block.style, { spaceBefore: 0, spaceAfter: 0, lineHeight: 20, spacingRule: 'exact', wordWrap: true,
    widowControl: true, keepLines: false, keepNext: false, pageBreakBefore: false, ...patch })
  return block
}
function fixture(widths, text, prefix = false) {
  const value = createBlankDocument(); value.id = 'destination-widow'
  value.metadata.documentCompatibility = { version: 1, mode: 15 }
  value.page = { width: widths.reduce((sum, width) => sum + width, 40 + 20 * (widths.length - 1)), height: 140,
    marginLeft: 20, marginRight: 20, marginTop: 20, marginBottom: 20 }
  value.sectionSetup = { columnProperties: widths.map((width, index) => ({ width, paddingEnd: index + 1 < widths.length ? 20 : 0 })) }
  value.blocks = [...(prefix ? [paragraph('prefix', 'P', { widowControl: false })] : []), paragraph('subject', text)]
  return value
}
function empty(flow) {
  return { width: 0, height: 0, pages: flow.pages, pageContent: [], lines: [], cells: [], images: [], dividers: [],
    columnSeparators: [], pageHeaderFooters: [], headings: [] }
}
function run(value, setup, options = {}) {
  const flow = new DocumentSectionFlow(value, options), result = empty(flow)
  setup?.(flow)
  appendDocumentBlocks(value.blocks, flow, result, measurer, { balanceColumns: false })
  return { flow, result }
}
const lines = result => result.lines.filter(line => line.target.blockId === 'subject')
const at = (result, page, column) => lines(result).filter(line => line.page === page && line.column === column)
const source = result => lines(result).flatMap(line => line.glyphs).map(glyph => glyph.text).join('')

test('narrow to wide pagination moves an extra source row when the destination would otherwise contain one line', () => {
  const value = fixture([80, 200], 'B'.repeat(56)), before = structuredClone(value), { result } = run(value)
  assert.equal(at(result, 0, 0).length, 4); assert.equal(at(result, 0, 1).length, 2)
  assert.equal(source(result), 'B'.repeat(56)); assert.deepEqual(value, before)
})

test('several narrow rows can move together until the much wider destination has two actual rows', () => {
  const value = fixture([80, 320], 'B'.repeat(56)), { result } = run(value)
  assert.equal(at(result, 0, 0).length, 2); assert.equal(at(result, 0, 1).length, 2)
  assert.equal(source(result), 'B'.repeat(56)); assert.equal(result.pages.length, 1)
})

test('wide to narrow pagination retains the full source frame when its one old-width tail becomes two destination rows', () => {
  const value = fixture([200, 80], 'B'.repeat(110)), { result } = run(value)
  assert.equal(at(result, 0, 0).length, 5); assert.equal(at(result, 0, 1).length, 2)
  assert.equal(source(result), 'B'.repeat(110))
})

test('an uncommitted fragment moves whole when any smaller move would leave an orphan on the current side', () => {
  const value = fixture([80, 360], 'B'.repeat(44), true), before = structuredClone(value), { result } = run(value)
  assert.equal(at(result, 0, 0).length, 0); assert.equal(at(result, 0, 1).length, 2)
  assert.equal(result.lines.find(line => line.target.blockId === 'prefix').column, 0)
  assert.equal(source(result), 'B'.repeat(44)); assert.deepEqual(value, before)
})

test('whole-fragment destination probing applies the existing moved-opening spacing rule', () => {
  const value = fixture([80, 360], 'B'.repeat(44), true), subject = value.blocks.at(-1)
  subject.style.spaceBefore = 24
  const before = structuredClone(value), { result } = run(value), first = lines(result)[0]
  assert.equal(first.column, 1); assert.equal(first.paragraphSpaceBefore, 0)
  const column = result.pages[0].sections.find(section => section.fragment === first.sectionFragment).columns[1]
  assert.equal(first.y, column.y); assert.equal(source(result), 'B'.repeat(44)); assert.deepEqual(value, before)
})

test('destination-only wrap obstacles participate in suffix reflow without moving the original image owner', () => {
  const value = fixture([80, 200], 'B'.repeat(56)), { result } = run(value, flow => {
    const next = flow.section.columns[1]
    flow.addImageObstacle({ x: next.x, y: next.y, width: 120, height: 100, wrappingStyle: 'wrapSquare', wrapSide: 'right' }, 'other-owner')
  })
  assert.equal(at(result, 0, 0).length, 5); assert.equal(at(result, 0, 1).length, 2)
  assert.equal(source(result), 'B'.repeat(56))
})

test('the last narrow column probes the next physical page first column before committing its tail', () => {
  const value = fixture([200, 80], 'B'.repeat(56)), { result } = run(value, flow => flow.nextColumn())
  assert.equal(at(result, 0, 1).length, 4); assert.equal(at(result, 1, 0).length, 2)
  assert.equal(source(result), 'B'.repeat(56)); assert.equal(result.pages.length, 2)
})

test('a continuous section probes the new margins of its next physical page', () => {
  const value = fixture([80], 'B'.repeat(56), true)
  value.page.width = 360; value.page.marginLeft = 140; value.page.marginRight = 140
  delete value.sectionSetup
  const boundary = { ...paragraph('wider', '', { widowControl: false }), type: 'sectionBreak', runs: [],
    sectionBreak: { type: 'continuous', setup: { marginLeft: 20, marginRight: 20, columnCount: 1, columnGap: 0 } } }
  value.blocks.splice(1, 0, boundary)
  const before = structuredClone(value), { result } = run(value)
  assert.equal(at(result, 0, 0).length, 2); assert.equal(at(result, 1, 0).length, 2)
  assert.equal(result.pages[1].content.width, 320); assert.equal(source(result), 'B'.repeat(56)); assert.deepEqual(value, before)
})

test('UTF16 source boundaries and manual line breaks remain exact after destination-width reflow', () => {
  for (const text of ['A😀B'.repeat(16), 'B'.repeat(44) + '\u2028C']) {
    const value = fixture([80, 200], text), before = structuredClone(value), { result } = run(value)
    assert.equal(source(result), text.replaceAll('\u2028', '')); assert.equal(lines(result).at(-1).end, text.length)
    for (const line of lines(result)) for (const offset of [line.start, line.end]) {
      assert.ok(offset >= 0 && offset <= text.length)
      assert.equal(offset > 0 && /[\uD800-\uDBFF]/u.test(text[offset - 1]) && /[\uDC00-\uDFFF]/u.test(text[offset] ?? ''), false)
    }
    assert.ok(at(result, 0, 1).length >= 2); assert.deepEqual(value, before)
  }
})

test('a destination too short for two rows preserves finite progress instead of repeatedly deferring the tail', () => {
  const value = fixture([200, 80], 'B'.repeat(56)), { result } = run(value, flow => flow.nextColumn(),
    { reservedPageBottom: new Map([[1, 70]]) })
  assert.equal(at(result, 0, 1).length, 5, JSON.stringify(lines(result).map(line => [line.page, line.column, line.start, line.end, line.y, line.height]))); assert.equal(at(result, 1, 0).length, 1)
  assert.equal(source(result), 'B'.repeat(56)); assert.equal(result.pages.length, 2)
})

test('read-only previews match real next-column geometry, margins, reservations and active container insets', () => {
  for (const widths of [[80, 200], [80]]) {
    const value = fixture(widths, 'B'), flow = new DocumentSectionFlow(value, { reservedPageBottom: new Map([[1, 30]]) })
    flow.consume(20)
    flow.withColumnInsets(5, 7, () => {
      const before = structuredClone(flow.pages), cursor = flow.cursor, active = flow.column
      const preview = flow.nextParagraphFrame(), again = flow.nextParagraphFrame()
      assert.deepEqual(preview, again); assert.deepEqual(flow.pages, before); assert.equal(flow.cursor, cursor); assert.equal(flow.column, active)
      flow.nextColumn()
      assert.deepEqual(preview.column, flow.column); assert.deepEqual(preview.location, flow.location)
      assert.equal(preview.page.index, flow.page.index); assert.deepEqual(preview.page.content, flow.page.content)
      assert.equal(preview.fullContentHeight, flow.fullPageContentHeight)
    })
  }
})

test('preview does not invoke custom page providers or page-transition hooks that own other layout state', () => {
  const value = fixture([80], 'B'), base = new DocumentSectionFlow(value).page
  let providerCalls = 0, transitionCalls = 0
  const flow = new DocumentSectionFlow(value, { pageFrame: () => { providerCalls++; return base }, beforePageOverflow: () => { transitionCalls++ } })
  const before = structuredClone(flow.pages)
  assert.equal(providerCalls, 1); assert.equal(flow.nextParagraphFrame(), undefined)
  assert.equal(providerCalls, 1); assert.equal(transitionCalls, 0); assert.deepEqual(flow.pages, before)
})

test('ordinary same-width intermediate columns still inspect a later wider terminal frame before committing', () => {
  const value = fixture([80, 80, 320], 'B'.repeat(72)), flow = new DocumentSectionFlow(value), result = empty(flow)
  flow.section.columns[1].height = 40
  const before = structuredClone(value)
  appendDocumentBlocks(value.blocks, flow, result, measurer, { balanceColumns: false })
  assert.equal(at(result, 0, 0).length, 4)
  assert.equal(at(result, 0, 1).length, 0); assert.equal(at(result, 0, 2).length, 2)
  assert.equal(source(result), 'B'.repeat(72)); assert.deepEqual(value, before)
})

test('ordinary private content routes do not mutate actual multi-column used heights', () => {
  const value = fixture([80, 120, 200], 'B'), flow = new DocumentSectionFlow(value)
  flow.consume(20)
  const before = structuredClone(flow.pages), cursor = flow.cursor, next = flow.nextParagraphFrame()
  const later = next.nextAfterContent(40), following = later.nextAfterContent(60)
  assert.equal(later.column.width, 200); assert.equal(following.page.index, 1)
  assert.equal(following.column.width, 80); assert.deepEqual(flow.pages, before); assert.equal(flow.cursor, cursor)
  flow.nextColumn(); flow.consume(40); flow.nextColumn()
  assert.deepEqual(later.column, flow.column); assert.equal(later.cursor, flow.cursor)
})
