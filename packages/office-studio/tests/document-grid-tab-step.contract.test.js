import { documentGridInkGlyph } from '../src/features/document/layout/document-grid-ink.ts'
import { normalizeParsedDocumentGrid } from '../src/parser/documentSectionGeometry.ts'
import { documentParagraphToBody } from '../src/api/document-body-paragraph.ts'
import { documentParagraphFormat, applyDocumentParagraphFormat } from '../src/features/document/model/document-paragraph-format-revisions.ts'
import { normalizeDocument } from '../src/parser/documentNormalizer.ts'
import { documentPhysicalLineHeight, wrapRuns } from '../src/features/document/layout/document-text-layout.ts'
import { layoutDocumentBlockHostInspection } from '../src/features/document/layout/document-block-host-inspection.ts'
import { documentCodeTabAdvance } from '../src/features/document/code-blocks/document-code-tabs.ts'
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { documentStoryParagraphs } from '../src/features/document/model/document-story.ts'
import { EMPTY_SECTION_HEADER_FOOTER } from '../src/features/document/services/section-header-footer.ts'
import { createParagraph, createRun } from '../src/features/document/model/document-model.ts'
import { layoutDocument } from '../src/features/document/layout/document-layout.ts'
import { documentSectionTabDisplay, documentTocLayoutContext } from '../src/features/document/toc/document-toc-layout-context.ts'
import { documentPositionedTab } from '../src/features/document/layout/document-positioned-tab.ts'
import { measureDocumentParagraphLines, documentParagraphTextTabs } from '../src/features/document/layout/document-paragraph-layout.ts'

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


test('section grids use the local break owner and reset at an unconfigured continuous section', () => {
  const model = createBlankDocument(), text = id => ({ ...createParagraph('a\tb'), id })
  const section = (id, value) => ({ ...createParagraph(), type: 'sectionBreak', runs: [], id,
    sectionBreak: { type: 'continuous', setup: {} }, metadata: { univerBodySectionSource: { sectionId: 'public-' + id, ...value } } })
  model.metadata = { documentStyle: { defaultTabStop: 4 }, univerBodyFirstSectionSource: { gridType: 2, charSpace: 6 } }
  model.blocks = [text('a'), section('local', { gridType: 3, charSpace: 9 }), text('b'), section('empty', {}), text('c')]
  const before = structuredClone(model), base = documentTocLayoutContext(model)
  const local = documentSectionTabDisplay(base, 'local')
  assert.equal(documentParagraphTextTabs(model.blocks[0], base).grid.stepPx, 24)
  assert.equal(documentParagraphTextTabs(model.blocks[2], local).grid.stepPx, 36)
  assert.equal(documentParagraphTextTabs(model.blocks[2], documentSectionTabDisplay(local, 'first')).grid.stepPx, 36)
  assert.equal(documentParagraphTextTabs(model.blocks[4], documentSectionTabDisplay(base, 'empty')).grid.stepPx, 4)
  const layout = layoutDocument(model, { measure: text => text.length * 2 })
  const advance = id => layout.lines.find(line => line.target.blockId === id).glyphs.find(glyph => glyph.text === '\t').width
  assert.deepEqual(['a', 'b', 'c'].map(advance), [19, 29.5, 2])
  assert.deepEqual(model, before)
})

test('section grid never replaces an explicit tab or a paragraph opting out of grid spacing', () => {
  const model = createBlankDocument(), block = createParagraph('a\tb')
  model.metadata = { documentStyle: { defaultTabStop: 5 }, univerBodyFirstSectionSource: { gridType: 3, charSpace: 7 } }
  block.metadata.univerBodyParagraphSource = { version: 1, paragraph: { paragraphStyle: { defaultTabStop: 3,
    tabStops: [{ offset: 41, alignment: 2 }] } } }
  for (const [snap, interval] of [[true, 21], [false, 3]]) {
    block.style.snapToGrid = snap
    const { grid } = documentParagraphTextTabs(block, documentTocLayoutContext(model))
    assert.equal(grid.defaultStepPx, interval)
    assert.equal(grid.nativeStops[0].positionPx, 41)
  }
})


test('linked legacy stories measure PAGE before a tab in the physical section and keep atomic input ranges', () => {
  const model = createBlankDocument(), text = '\tX', footer = 'א\tב'
  const story = (value, direction) => ({ runs: [createRun(value)],
    paragraphs: documentStoryParagraphs(value, { ...createParagraph().style, direction }) })
  model.metadata = { documentStyle: { defaultTabStop: 4 }, univerBodyFirstSectionSource: { gridType: 2, charSpace: 6 } }
  model.sectionSetup = { pageNumberStart: 19 }
  model.blocks = [createParagraph('a'), { ...createParagraph(), type: 'sectionBreak', runs: [], id: 'second',
    sectionBreak: { type: 'nextPage', setup: {} }, metadata: { univerBodySectionSource: { gridType: 3, charSpace: 9 } } }, createParagraph('b')]
  model.sectionHeaderFooters = { first: { ...EMPTY_SECTION_HEADER_FOOTER, header: text, footer,
    storyContent: { header: story(text, 'ltr'), footer: story(footer, 'rtl') },
    pageFields: [{ story: 'header', field: 'PAGE', offset: 0, instruction: 'PAGE', cachedResult: '19' }] },
    second: { ...EMPTY_SECTION_HEADER_FOOTER, linkToPrevious: true } }
  const before = structuredClone(model), pages = layoutDocument(model, { measure: value => value.length * 2 }).pageHeaderFooters
  assert.deepEqual(pages.map(page => page.sectionId), ['first', 'second'])
  for (const [i, page] of pages.entries()) {
    const step = [24, 36][i], header = page.headerLayoutLines[0].glyphs
    const tab = header.find(glyph => glyph.text === '\t')
    assert.deepEqual([tab.offset, tab.end, tab.width], [1, 2, step - 4 - [6, 9][i]])
    assert.ok(header.filter(glyph => /\d/.test(glyph.text)).every(glyph => glyph.offset === 0 && glyph.end === 1))
    assert.equal(page.footerLayoutLines[0].glyphs.find(glyph => glyph.text === '\t').width, step - 2 - [3, 4.5][i])
  }
  assert.deepEqual(model, before)
})


test('inspection uses the grid of the stored story even when the visible header links to the previous section', () => {
  const model = createBlankDocument(), value = 'a\tb', host = { kind: 'story', story: 'header', sectionId: 'later' }
  const block = createParagraph(value)
  model.metadata = { documentStyle: { defaultTabStop: 4 }, univerBodyFirstSectionSource: { gridType: 2, charSpace: 6 } }
  model.blocks = [createParagraph('A'), { ...createParagraph(), type: 'sectionBreak', id: host.sectionId, runs: [],
    sectionBreak: { type: 'nextPage', setup: {} }, metadata: { univerBodySectionSource: { gridType: 3, charSpace: 9 } } }, createParagraph('B')]
  model.sectionHeaderFooters = { first: { ...EMPTY_SECTION_HEADER_FOOTER, header: 'visible' },
    later: { ...EMPTY_SECTION_HEADER_FOOTER, linkToPrevious: true, header: value, storyContent: {
      header: { blocks: [block], runs: block.runs, paragraphs: documentStoryParagraphs(value, block.style) },
    } } }
  const before = structuredClone(model)
  const inspected = layoutDocumentBlockHostInspection(model, host, { measure: text => text.length * 2 })
  const line = inspected.auxiliaryContent.flatMap(fragment => fragment.lines).find(line => line.target.blockId === block.id)
  assert.equal(line.glyphs.find(glyph => glyph.text === '\t').width, 29.5)
  assert.deepEqual(inspected.inspectionHost, host)
  assert.deepEqual(model, before)
})


test('fixed paragraph stops use tab order and reset at a physical break without borrowing the indent', () => {
  const block = createParagraph('AAAA\tx\ty\nZ\tQ')
  block.metadata.univerBodyParagraphSource = { version: 1, paragraph: { paragraphStyle: {
    fixedTabStops: 1, tabStops: [{ offset: 36, alignment: 1 }, { offset: 8, alignment: 1, leader: 2 }],
  } } }
  const original = structuredClone(block)
  const { grid, offsets } = documentParagraphTextTabs(block)
  const lines = wrapRuns(block.runs, 100, { measure: text => text.length * 3 }, false, 14, undefined, undefined,
    { paragraphTabGrid: grid, paragraphTabOffsets: offsets, tabOriginPx: () => 11 })
  const tabs = lines.map(line => line.glyphs.filter(glyph => glyph.text === '\t').map(glyph => [glyph.tab.positionPx, glyph.width]))
  assert.deepEqual(tabs, [[[8, 0], [36, 21]], [[8, 5]]])
  assert.deepEqual(block, original)
})

test('zero automatic step still permits authored fixed stops, clear and direct false override inheritance', () => {
  const block = createParagraph('a\tb\tc')
  block.metadata.univerParagraphPaginationResolution = { version: 1, inherited: { fixedTabStops: 1,
    tabStops: [{ offset: 4, alignment: 1 }, { offset: 20, alignment: 2 }] } }
  const direct = { tabStops: [{ offset: 4, clear: true }] }
  block.metadata.univerBodyParagraphSource = { version: 1, paragraph: { paragraphStyle: direct } }
  const { grid, offsets } = documentParagraphTextTabs(block, { tabCharacterGrid: 0 })
  assert.equal(grid.fixedTabStops, true)
  const [line] = wrapRuns(block.runs, 60, { measure: value => value.length * 2 }, false, 14, undefined, undefined,
    { paragraphTabGrid: grid, paragraphTabOffsets: offsets })
  assert.deepEqual(line.glyphs.filter(glyph => glyph.text === '\t').map(glyph => glyph.width), [17, 0])
  direct.fixedTabStops = 0
  assert.equal(documentParagraphTextTabs(block).grid.fixedTabStops, undefined)
})


for (const [relativeTo, alignment, expected] of [['margin', 3, 460], ['indent', 3, 420], ['margin', 2, 190], ['indent', 2, 180]]) {
  test(`positioned tab from ${relativeTo} resolves alignment ${alignment} against the physical column`, () => {
    const frame = { width: 600, indentStart: 20, indentEnd: 40 }
    const positionedTab = { relativeTo, alignment, leader: 2 }
    const explicit = { univerTextStyle: { positionedTab } }
    const inherited = { univerTextStyleResolution: { version: 1, inherited: { positionedTab } } }
    for (const source of [explicit, inherited]) {
      const measured = documentPositionedTab(source, frame, 80, 60, 36)
      assert.equal(measured.advance, expected)
      assert.equal(measured.leader, 'dots')
    }
    assert.equal(documentPositionedTab({ ...inherited, univerTextStyle: { positionedTab: null } }, frame, 80, 60, 36), undefined)
  })
}

test('an indented positioned tab owns the entire following field, not the first word or the next paragraph stop', () => {
  const block = createParagraph('A\tone two')
  block.style.indentFirstLine = 28
  block.metadata.univerBodyParagraphSource = { version: 1, paragraph: { paragraphStyle: {
    fixedTabStops: 1, tabStops: [{ offset: 35, alignment: 1 }],
  } } }
  block.runs[0].metadata = { univerTextStyle: { positionedTab: { relativeTo: 'margin', alignment: 3, leader: 3 } } }
  const before = structuredClone(block)
  const { lines } = measureDocumentParagraphLines(block, undefined, 120, { measure: value => value.length * 4 })
  assert.equal(lines.length, 1)
  const tab = lines[0].glyphs.find(glyph => glyph.text === '\t')
  assert.deepEqual([tab.offset, tab.end, tab.width, tab.tab.positionPx, tab.tab.leader], [1, 2, 60, 120, 'dashes'])
  assert.equal(lines[0].width, 92)
  assert.deepEqual(block, before)
})

test('positioned tab in a legacy header measures the expanded PAGE field and preserves its source range', () => {
  const model = createBlankDocument(), text = '\t', run = createRun(text)
  run.metadata = { univerTextStyle: { positionedTab: { relativeTo: 'indent', alignment: 3 } } }
  const style = { ...createParagraph().style, indentStart: 12, indentEnd: 20 }
  model.sectionSetup = { pageNumberStart: 23 }
  model.sectionHeaderFooters = { first: { ...EMPTY_SECTION_HEADER_FOOTER, header: text,
    storyContent: { header: { runs: [run], paragraphs: documentStoryParagraphs(text, style) } },
    pageFields: [{ story: 'header', field: 'PAGE', offset: 1, instruction: 'PAGE', cachedResult: '1' }] } }
  const page = layoutDocument(model, { measure: value => value.length * 4 }).pageHeaderFooters[0]
  const glyphs = page.headerLayoutLines[0].glyphs
  const tab = glyphs.find(glyph => glyph.text === '\t')
  assert.equal(tab.width, page.width - 12 - 20 - 8)
  const digits = glyphs.filter(glyph => /\d/.test(glyph.text))
  assert.equal(digits.map(glyph => glyph.text).join(''), '23')
  assert.ok(digits.every(glyph => glyph.offset === 1 && glyph.end === 2))
})


test('DOCX positioned tabs retain one UTF-16 slot without changing the next regular tab', () => {
  const tab = { alignment: 3, relativeTo: 'indent', leader: 6 }
  const open = (positionedTab, text = '\t') => normalizeDocument({ schemaVersion: 1, parserVersion: 'contract',
    format: 'docx', fileName: 'tabs.docx', size: 100, model: 'document', payload: { modelType: 'document',
      data: { documentId: 'tabs', blocks: [{ id: 'p', type: 'paragraph', content: `A😀${text}\tB`, details: {
        inlines: [{ type: 'text', text: 'A😀', start: 0, end: 3 }, { type: 'text', text, start: 3, end: 4,
          sourceFormat: { version: 1, namespaces: {}, positionedTab } },
        { type: 'text', text: '\t', start: 4, end: 5 }, { type: 'text', text: 'B', start: 5, end: 6 }],
      } }] } }, diagnostics: { warnings: [], errors: [], stats: {}, capabilities: [] } })
  const { runs } = open(tab).blocks[0]
  assert.equal(runs.map(run => run.text).join(''), 'A😀\t\tB')
  const resolve = run => documentPositionedTab(run.metadata, { width: 600, indentStart: 20, indentEnd: 40 }, 80, 60, 12)
  assert.equal(resolve(runs[1]).advance, 420)
  assert.equal(resolve(runs[1]).leader, 'middleDots')
  assert.equal(resolve(runs[2]), undefined)
  assert.throws(() => open(tab, 'x'), /定位制表符/)
  for (const invalid of [{ leader: 5 }, { alignment: 0 }, { relativeTo: 'page' }]) {
    assert.throws(() => open({ ...tab, ...invalid }), /定位制表符/)
  }
})

test('native grid DTO binds to current section identities without treating signed spacing as Canvas pixels', () => {
  const section = (startNodeIndex, gridType) => ({ startNodeIndex, geometry: { version: 1, gridType },
    sectionPropertiesXml: '<w:sectPr><w:docGrid w:charSpace="-4096"/></w:sectPr>' })
  const data = { documentId: 'grid-doc', defaultTabStopTwips: 480,
    sectionLayout: [section(0, 0), section(5, 1), section(9, 3)], blocks: [
      { id: 'a', type: 'text', content: 'before' },
      { id: 'grid-doc-section-break-9', type: 'text', details: { sectionBreak: { type: 'continuous' } } },
      { id: 'b', type: 'text', content: 'a\tb' },
    ] }
  const envelope = { schemaVersion: 1, parserVersion: 'contract', format: 'docx', fileName: 'grid.docx', size: 1,
    model: 'document', payload: { modelType: 'document', data }, diagnostics: { warnings: [], errors: [], stats: {}, capabilities: [] } }
  const model = normalizeDocument(envelope), marker = model.blocks.find(block => block.type === 'sectionBreak')
  assert.equal(model.metadata.univerBodyFirstSectionSource.gridType, 0)
  assert.deepEqual(model.metadata.officeSectionLayoutOwners.ids, ['first', null, marker.id])
  const descriptor = marker.metadata.univerBodySectionSource
  assert.equal(descriptor.gridType, 3)
  assert.equal(descriptor.charSpace, undefined)
  const step = () => documentParagraphTextTabs(model.blocks.at(-1), documentSectionTabDisplay(documentTocLayoutContext(model), marker.id)).grid.defaultStepPx
  assert.equal(step(), 32)
  descriptor.charSpace = 6
  assert.equal(step(), 192)
  descriptor.gridType = 1
  assert.equal(step(), 32)
  for (const invalid of [-1, 4, 1.5, '2', null]) {
    data.sectionLayout[2].geometry.gridType = invalid
    assert.throws(() => normalizeDocument(envelope), /网格类型/)
  }
})

test('native paragraph intervals enter the public style once and follow format rejection and clear', () => {
  const native = { version: 1, defaultTabStop: 12.375, fixedTabStops: 1, stops: [{ positionTwips: 300, alignment: 'center' }] }
  const data = { documentId: 'tab-edit', defaultTabStopTwips: 720, blocks: [
    { id: 'custom', type: 'text', content: 'X\tY', details: { officeParagraphTabs: native } },
    { id: 'normal', type: 'text', content: 'X\tY' },
  ] }
  const envelope = { schemaVersion: 1, parserVersion: 'contract', format: 'docx', fileName: 'tabs.docx', size: 1,
    model: 'document', payload: { modelType: 'document', data }, diagnostics: { warnings: [], errors: [], stats: {}, capabilities: [] } }
  const model = normalizeDocument(envelope), [block, normal] = model.blocks
  const grid = owner => documentParagraphTextTabs(owner, documentTocLayoutContext(model)).grid
  assert.equal(grid(block).defaultStepPx, 12.375)
  assert.equal(grid(block).fixedTabStops, true)
  assert.equal(grid(block).nativeStops[0].positionPx, 20)
  assert.equal(grid(normal).defaultStepPx, 48)
  assert.equal(documentParagraphToBody(block, 3).paragraphStyle.defaultTabStop, 12.375)
  const before = documentParagraphFormat(block)
  delete block.metadata.univerBodyParagraphSource
  assert.equal(grid(block).defaultStepPx, 48)
  applyDocumentParagraphFormat(block, before)
  assert.equal(grid(block).defaultStepPx, 12.375)
  const style = block.metadata.univerBodyParagraphSource.paragraph.paragraphStyle
  style.fixedTabStops = 0
  style.defaultTabStop = 0
  assert.equal(grid(block).defaultStepPx, 0)
  assert.equal(grid(block).fixedTabStops, undefined)
  delete style.defaultTabStop
  assert.equal(grid(block).defaultStepPx, 48)
  assert.equal(native.defaultTabStop, 12.375)
  for (const invalid of [{ fixedTabStops: 2 }, { defaultTabStop: -1 }]) {
    data.blocks[0].details.officeParagraphTabs = { ...native, ...invalid }
    assert.throws(() => normalizeDocument(envelope), /制表/)
  }
})


test('native signed grid dimensions affect active glyphs and tabs once and preserve UTF-16 coordinates', () => {
  const grid = normalizeParsedDocumentGrid({ version: 1, gridType: 3, gridCharSpace4096: -4608, gridLinePitchTwips: 360 })
  assert.equal(grid.charSpace, -1.5)
  assert.equal(grid.linePitch, 24)
  const block = createParagraph('中A\tB'), model = createBlankDocument()
  model.metadata = { univerBodyFirstSectionSource: grid }
  block.metadata.univerBodyParagraphSource = { version: 1, paragraph: { paragraphStyle: { tabStops: [{ alignment: 1, offset: 32 }] } } }
  const measure = () => measureDocumentParagraphLines(block, undefined, 300, { measure: () => 8 }, documentTocLayoutContext(model)).lines[0]
  const [han, latin, tab] = measure().glyphs
  assert.deepEqual([han.width, latin.width, tab.width], [6.5, 7.25, 18.25])
  assert.equal(documentGridInkGlyph({ ...han, x: 20 }).x, 19.25)
  assert.deepEqual([han.offset, han.end, latin.end, tab.end], [0, 1, 2, 3])
  block.style.snapToGrid = false
  assert.deepEqual(measure().glyphs.map(g => g.width), [8, 8, 16, 8])
  for (const invalid of ['12', 1.5, -2147483649, null]) assert.throws(() => normalizeParsedDocumentGrid({ version: 1, gridCharSpace4096: invalid }))
})

test('line grid follows current section, exact spacing and table compatibility through remeasurement', () => {
  const model = createBlankDocument(), block = createParagraph('A')
  model.metadata = { univerBodyFirstSectionSource: { gridType: 1, linePitch: 36 } }
  Object.assign(block.style, { spacingRule: 'auto', lineHeight: 1.5 })
  delete block.style.snapToGrid
  const height = table => measureDocumentParagraphLines(block, undefined, 150, { measure: () => 6 }, documentTocLayoutContext(model),
    undefined, 0, 0, 200, table).heights[0]
  assert.equal(height(false), 54)
  assert.ok(height(true) < 54)
  model.metadata.documentCompatibility = { version: 1, adjustLineHeightInTable: true }
  assert.equal(height(true), 54)
  block.style.snapToGrid = false
  assert.ok(height(false) < 54)
  block.style.snapToGrid = true
  Object.assign(block.style, { spacingRule: 'exact', lineHeight: 19 })
  assert.equal(height(true), 19)
})

test('grid fallback, inline extents and multiline paragraph leading use distinct physical advances', () => {
  const model = createBlankDocument(), block = createParagraph('A')
  const section = { gridType: 1 }
  model.metadata = { univerBodyFirstSectionSource: section }
  assert.equal(documentTocLayoutContext(model).gridMetrics.pitch, 15.6)
  section.linePitch = 0
  assert.equal(documentTocLayoutContext(model).gridMetrics, undefined)
  section.linePitch = 20
  const display = documentTocLayoutContext(model)
  Object.assign(block.style, { snapToGrid: true, lineHeight: 1.5, spacingRule: 'auto', spaceAfter: 10 })
  const text = { fontHeight: 15, glyphs: [{ width: 7 }] }
  const inline = { fontHeight: 33, glyphs: [{ width: 7, imageAtom: {} }] }
  const height = (lines, index = 0, marker = 0) => documentPhysicalLineHeight(lines, index, index, marker, block.style, display)
  assert.equal(height([text]), 30)
  assert.equal(height([text], 0, 20), 40)
  assert.equal(height([text, text]), 40)
  assert.equal(height([text, text], 1), 40)
  assert.equal(height([text, inline]), 30)
  assert.equal(height([text, inline], 1), 33)
  block.style.spaceAfter = 9
  assert.equal(height([text, text]), 30)
})
