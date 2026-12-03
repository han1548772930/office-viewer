import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph } from '../src/features/document/model/document-model.ts'
import { defaultDocumentCalloutConfig, defaultDocumentCodeConfig } from '../src/features/document/model/document-structural-blocks.ts'
import { projectDocumentStoryBlocks } from '../src/features/document/model/document-story-blocks.ts'
import { insertDocumentNote } from '../src/features/document/notes/document-note-editing.ts'
import { validateDocumentNoteContent } from '../src/features/document/notes/document-note-content.ts'
import { setDocumentNoteSettings } from '../src/features/document/notes/document-note-settings.ts'
import { layoutDocument } from '../src/features/document/layout/document-layout.ts'
import { translateDocumentNoteContent } from '../src/features/document/layout/document-note-layout-common.ts'
import { createSheetWatermark } from '../src/features/sheet-watermark/sheet-watermark-model.ts'
import { documentWatermarkPageAnchors } from '../src/features/document/watermark/document-watermark-page-anchors.ts'
import { documentWatermarkBreakAdjustments, documentWatermarkBreakPageSource } from '../src/features/document/watermark/document-watermark-break-flow.ts'
import { documentWatermarkStructurePageSource } from '../src/features/document/watermark/document-watermark-structural-flow.ts'
import { documentWatermarkNoteDecorationProjections } from '../src/features/document/watermark/document-watermark-note-decoration-projection.ts'

// These drafts exercise the production layout, not hand-authored page arrays.
// Native Word pagination and Fields.Update remain separate acceptance checks.
const measurer = { measure: text => [...text].length * 6 }
function paragraph(id, text = '') {
  const value = createParagraph(text)
  value.id = id; value.runs[0].id = `${id}-run`; value.runs[0].fontSize = 12
  value.style = { ...value.style, spacingRule: 'exact', lineHeight: 20, spaceBefore: 0, spaceAfter: 0, wordWrap: true }
  return value
}
const boundary = (id, type, sectionType = 'nextPage') => ({ ...paragraph(id), type, runs: [],
  ...(type === 'sectionBreak' ? { sectionBreak: { type: sectionType } } : {}) })
function documentWith(blocks) {
  const value = createBlankDocument()
  value.id = 'empty-source-pages'; value.blocks = blocks
  value.page = { width: 320, height: 200, marginTop: 20, marginBottom: 20, marginLeft: 20, marginRight: 20 }
  value.sectionHeaderFooters = { first: { differentFirstPage: false, differentOddEven: false, linkToPrevious: false } }
  return value
}
function authorForPage(index) {
  return { version: 1, rules: [{ id: 'watermark', scope: { kind: 'pages', startPage: index + 1, endPage: index + 1 },
    layer: 'behindText', watermark: createSheetWatermark('text', { content: 'Physical page' }) }] }
}
function structured(kind, id = kind, children = []) {
  return { ...paragraph(id), type: kind, runs: [], children,
    ...(kind === 'callout' ? { callout: { ...defaultDocumentCalloutConfig(), showIcon: false } } : {}),
    ...(kind === 'code' ? { code: { ...defaultDocumentCodeConfig(), showLineNumbers: false } } : {}) }
}
function columns(minHeight = 400, stacked = false, empty = false) {
  return { ...paragraph('columns'), type: 'columns', runs: [], columns: { version: 1, minHeight, horizontalPadding: 8, gap: 16,
    layout: 'fixed', responsive: stacked ? 'stack' : 'shrink', columns: ['left', 'right'].map(id => ({ id, widthRatio: 1,
      ...(stacked ? { minWidth: 260 } : {}), blocks: empty ? [] : [paragraph(`${id}-source`, id)] })) } }
}
const story = blocks => projectDocumentStoryBlocks({ blocks, runs: [], paragraphs: [] }, 'display').content
function noteDocument(kind, noteBlocks, separatorBlocks = [], noticeBlocks = []) {
  const value = documentWith([paragraph('reference', 'R')]), point = { blockId: 'reference', offset: 1 }
  insertDocumentNote(value, { anchor: point, focus: point }, kind, { noteId: 'note', content: story(noteBlocks) })
  setDocumentNoteSettings(value, kind, { separator: story(separatorBlocks), continuationSeparator: story([]),
    continuationNotice: story(noticeBlocks), ...(kind === 'footnote' ? { columnCount: 1 } : {}) })
  return value
}

test('consecutive authored page breaks expose middle and trailing empty-page boundaries', () => {
  const value = documentWith([boundary('first-break', 'pageBreak'), boundary('last-break', 'pageBreak')])
  const before = structuredClone(value), result = layoutDocument(value, measurer)
  assert.equal(result.pages.length, 3)
  assert.deepEqual(result.lines, [])
  assert.deepEqual(documentWatermarkBreakAdjustments(value, result), [{ blockId: 'last-break', owner: 'document', retainTrailingPage: true }])
  for (const [index, blockId, side] of [[0, 'first-break', 'before'], [1, 'last-break', 'before'], [2, 'last-break', 'after']]) {
    const plan = documentWatermarkPageAnchors(value, authorForPage(index), result)
    assert.equal(plan.anchors.length, 1)
    assert.equal(plan.anchors[0].blockId, blockId)
    assert.equal(plan.anchors[0].blockKind, 'break')
    assert.deepEqual(plan.anchors[0].breakSource, { kind: 'pageBreak', side, transition: 'page' })
    assert.equal(plan.anchors[0].carrier, 'headerPageField')
    assert.deepEqual(plan.unprojectedPages, [])
  }
  assert.deepEqual(value, before)
})

test.each(['section-first', 'page-first'])('the %s redundant boundary retains two real pages and an explicit native adjustment', order => {
  const pair = order === 'section-first' ? [boundary('section', 'sectionBreak'), boundary('page', 'pageBreak')]
    : [boundary('page', 'pageBreak'), boundary('section', 'sectionBreak')]
  const value = documentWith([paragraph('before', 'Before'), ...pair, paragraph('after', 'After')])
  const result = layoutDocument(value, measurer)
  assert.equal(result.pages.length, 2)
  assert.deepEqual(documentWatermarkBreakAdjustments(value, result), [{ blockId: 'page', owner: 'document',
    ...(order === 'section-first' ? { precedingSectionId: 'section' } : { followingSectionId: 'section' }) }])
  const reused = result.sourceBreaks.find(source => source.kind === (order === 'section-first' ? 'pageBreak' : 'sectionBreak'))
  assert.equal(reused.transition, 'none')
  if (order === 'page-first') assert.equal(reused.replacesPageBreakId, 'page')
})

test('an explicit column break stays on its physical page and publishes the real column transition', () => {
  const value = documentWith([boundary('column', 'columnBreak'), paragraph('tail', 'Tail')])
  value.sectionSetup = { columnCount: 2, columnGap: 16 }
  const result = layoutDocument(value, measurer)
  assert.equal(result.pages.length, 1)
  assert.deepEqual(result.sourceBreaks.map(source => [source.page, source.column, source.transition]), [[0, 0, 'column'], [0, 1, 'column']])
  assert.equal(documentWatermarkBreakPageSource(value, result, 0).breakSource.transition, 'column')
  assert.deepEqual(documentWatermarkBreakAdjustments(value, result), [])
})

test.each(['quote', 'callout', 'code'])('an empty %s frame retains author ownership for the generated native input paragraph', kind => {
  const value = documentWith([structured(kind)]), result = layoutDocument(value, measurer)
  assert.equal(result.pages.length, 1)
  assert.deepEqual(result.lines, [])
  const source = documentWatermarkStructurePageSource(value, result, 0)
  assert.equal(source.blockId, kind)
  assert.equal(source.blockKind, 'structure')
  assert.equal(source.structureSource.kind, kind)
  assert.equal(source.structureSource.row, 0)
  assert.equal(source.structureSource.consumedHeight, 0)
  assert.equal(source.structureSource.contentComplete, true)
  assert.equal(source.carrier, 'headerPageField')
})

test('horizontal column minima retain exact source progress on all empty continuation pages', () => {
  const value = documentWith([columns()]), before = structuredClone(value), result = layoutDocument(value, measurer)
  assert.equal(result.pages.length, 3)
  assert.deepEqual(result.structureFragments.filter(source => source.blockId === 'columns')
    .map(source => [source.page, source.row, source.consumedHeight, source.rowHeight, source.contentComplete]),
  [[0, 0, 0, 400, false], [1, 0, 160, 400, true], [2, 0, 320, 400, true]])
  for (const index of [1, 2]) {
    assert.equal(result.pageContent[index].lines.length, 0)
    const plan = documentWatermarkPageAnchors(value, authorForPage(index), result)
    assert.equal(plan.anchors[0].blockKind, 'structure')
    assert.equal(plan.anchors[0].structureSource.consumedHeight, index * 160)
    assert.deepEqual(plan.flowCuts.map(cut => [cut.pageIndex, cut.structureSource.consumedHeight]),
      [[index === 1 ? 2 : 1, index === 1 ? 320 : 160]])
    assert.deepEqual(plan.unprojectedPages, [])
  }
  assert.deepEqual(result.lines.map(line => line.target.blockId).sort(), ['left-source', 'right-source'])
  assert.deepEqual(value, before)
})

test('stacked columns publish each native row and author column ID, including the prior-row gap', () => {
  const value = documentWith([columns(240, true)]), result = layoutDocument(value, measurer)
  const sources = result.structureFragments.filter(source => source.blockId === 'columns')
  assert.equal(result.pages.length, 4)
  assert.deepEqual(sources.map(source => [source.page, source.row, source.columnId, source.consumedHeight, source.rowHeight]),
    [[0, 0, 'left', 0, 256], [1, 0, 'left', 160, 256], [2, 1, 'right', 0, 240], [3, 1, 'right', 160, 240]])
  const source = documentWatermarkStructurePageSource(value, result, 3)
  assert.equal(source.structureSource.row, 1)
  assert.equal(source.structureSource.columnId, 'right')
  assert.equal(source.structureSource.contentComplete, true)
  assert.deepEqual(result.lines.map(line => line.target.blockId).sort(), ['left-source', 'right-source'])
})

test('completely empty columns publish a real first native row rather than inventing an author text ID', () => {
  const value = documentWith([columns(72, false, true)]), result = layoutDocument(value, measurer)
  const source = documentWatermarkStructurePageSource(value, result, 0)
  assert.equal(source.blockId, 'columns')
  assert.deepEqual(source.structureSource, { kind: 'columns', row: 0, consumedHeight: 0, rowHeight: 72, contentComplete: true })
  assert.deepEqual(result.lines, [])
})

test.each(['footnote', 'endnote'])('the real %s auxiliary flow retains and translates break and minimum-row sources', kind => {
  const value = noteDocument(kind, [boundary('note-break', 'pageBreak'), columns(400, false, true)])
  const noteBlocks = (kind === 'footnote' ? value.footnotes : value.endnotes).note.content.blocks
  const breakId = noteBlocks.find(block => block.type === 'pageBreak').id
  const before = structuredClone(value), result = layoutDocument(value, measurer)
  const contents = result.auxiliaryContent.filter(content => content.host.kind === 'note' && content.host.noteId === 'note')
  assert.notEqual(breakId, 'note-break')
  assert.ok(contents.some(content => content.sourceBreaks?.some(source => source.blockId === breakId)))
  assert.ok(contents.some(content => content.structureFragments?.some(source => source.consumedHeight > 0 && source.contentComplete)))
  for (const content of contents) {
    const shifted = translateDocumentNoteContent(content, 17)
    for (const key of ['sourceBreaks', 'structureFragments', 'containers']) for (const [index, source] of (content[key] ?? []).entries()) {
      assert.equal(shifted[key][index].y, source.y + 17)
      assert.deepEqual(shifted[key][index].host, { kind: 'note', noteKind: kind, noteId: 'note' })
      assert.equal(shifted[key][index].page, source.page)
    }
  }
  assert.deepEqual(value, before)
})

test.each(['footnote', 'endnote'])('%s content retains authored paragraph breaks and rejects independent section settings', kind => {
  for (const type of ['pageBreak', 'columnBreak']) assert.doesNotThrow(() => validateDocumentNoteContent(story([boundary('break', type)]), kind))
  assert.throws(() => validateDocumentNoteContent(story([boundary('section', 'sectionBreak')]), kind), /分节/)
  assert.throws(() => validateDocumentNoteContent(story([{ ...boundary('break', 'pageBreak'), sectionBreak: { type: 'nextPage' } }]), kind), /分节/)
})

test.each(['footnote', 'endnote'])('a physical page occupied only by the %s initial separator references its real normal-note source', kind => {
  const separators = Array.from({ length: 20 }, (_, index) => paragraph(`separator-${index}`, `Separator ${index}`))
  const value = noteDocument(kind, [paragraph('note-body', 'Note source')], separators), before = structuredClone(value)
  const noteParagraph = (kind === 'footnote' ? value.footnotes : value.endnotes).note.content.blocks[0]
  const result = layoutDocument(value, measurer)
  const target = result.pages.find(page => result.noteDecorations.some(content => content.page === page.index && content.kind === 'separator')
    && result.pageContent[page.index].lines.length === 0 && !result.auxiliaryContent.some(content => content.page === page.index && content.lines.length))
  assert.ok(target, 'the production flow must preserve a separator-only physical page')
  const plan = documentWatermarkPageAnchors(value, authorForPage(target.index), result), anchor = plan.anchors[0]
  assert.equal(anchor.blockId, noteParagraph.id)
  assert.notEqual(anchor.blockId, 'note-body')
  assert.equal(anchor.owner, kind === 'footnote' ? 'footnotes' : 'endnotes')
  assert.equal(anchor.noteDecorationSource.noteId, 'note')
  assert.equal(anchor.noteDecorationSource.decoration, 'separator')
  assert.equal(anchor.noteDecorationSource.sourcePageIndex + anchor.noteDecorationSource.physicalPageDelta, target.index)
  assert.equal(anchor.noteDecorationSource.sourcePageNumber + anchor.noteDecorationSource.pageNumberDelta, target.pageNumber)
  assert.equal(anchor.noteReferenceSource.sourcePageIndex, 0)
  assert.equal(anchor.noteReferenceSource.sourcePageNumber + anchor.noteReferenceSource.pageNumberDelta, target.pageNumber)
  assert.notEqual(anchor.noteDecorationSource.physicalPageDelta, 0)
  assert.deepEqual(plan.unprojectedPages, [])
  assert.deepEqual(value, before)
})

test('a shared overflowing footnote separator projects every actual invocation and its real page geometry', () => {
  const separators = Array.from({ length: 20 }, (_, index) => paragraph(`separator-${index}`, `Separator ${index}`))
  const value = noteDocument('footnote', [paragraph('first-note', 'First note')], separators)
  value.blocks.push(...Array.from({ length: 4 }, (_, index) => boundary(`next-reference-${index}`, 'pageBreak')),
    paragraph('second-reference', 'Second'))
  const point = { blockId: 'second-reference', offset: 6 }
  insertDocumentNote(value, { anchor: point, focus: point }, 'footnote', { noteId: 'second-note', content: story([paragraph('second-body', 'Second note')]) })
  const before = structuredClone(value), result = layoutDocument(value, measurer)
  const overflowing = result.noteDecorations.find(fragment => fragment.kind === 'separator' && fragment.continuedAfter)
  assert.ok(overflowing, 'the real layout needs a multi-page separator invocation')
  const plan = documentWatermarkPageAnchors(value, authorForPage(overflowing.page), result)
  assert.deepEqual(plan.noteDecorationProjections.map(projection => projection.noteId).sort(), ['note', 'second-note'])
  for (const projection of plan.noteDecorationProjections) {
    const fragments = result.noteDecorations.filter(fragment => fragment.kind === 'separator' && fragment.sourceNoteId === projection.noteId)
    assert.deepEqual(projection.fragments.map(fragment => fragment.pageIndex), fragments.map(fragment => fragment.page))
    projection.fragments.forEach((fragment, index) => {
      const source = fragments[index], page = result.pages[source.page]
      assert.equal(fragment.lineTop, source.y - page.y)
      assert.equal(fragment.height, source.height)
      assert.equal(fragment.pageNumber, page.pageNumber)
      assert.equal(fragment.blockId, source.lines[0].target.cellBlockId ?? source.lines[0].target.blockId)
      assert.equal(fragment.offset, source.lines[0].start)
    })
  }
  assert.deepEqual(value, before, 'physical projections stay outside the author model')
  assert.deepEqual(documentWatermarkNoteDecorationProjections(value, result, []), [], 'unrequested overflow does not create a native projection')
})

test('separator invocation projections reject stale normal-note identity, UTF-16 boundaries and native geometry', () => {
  const separators = [paragraph('unicode-separator', 'A😀BC'), ...Array.from({ length: 19 }, (_, index) => paragraph(`separator-${index}`, `Separator ${index}`))]
  const value = noteDocument('footnote', [paragraph('note-body', 'Note')], separators), result = layoutDocument(value, measurer)
  const overflowing = result.noteDecorations.find(fragment => fragment.kind === 'separator' && fragment.continuedAfter)
  const anchors = [{ pageIndex: overflowing.page }]
  for (const patch of [fragment => { fragment.sourceNoteId = 'missing' }, fragment => { fragment.lines[0].start = 2 },
    fragment => { fragment.height = Number.NaN }, fragment => { fragment.height = -1 }, fragment => { fragment.y = -1 }]) {
    const stale = structuredClone(result), fragment = stale.noteDecorations.find(fragment => fragment.kind === 'separator' && fragment.continuedAfter)
    patch(fragment)
    assert.throws(() => documentWatermarkNoteDecorationProjections(value, stale, anchors), /注释|来源|边界|几何/)
  }
})

test('a separator page occupied by its authored break retains the real boundary block in the projection', () => {
  const separators = [boundary('separator-break', 'pageBreak'), ...Array.from({ length: 20 }, (_, index) => paragraph(`separator-${index}`, `Separator ${index}`))]
  const value = noteDocument('footnote', [paragraph('note-body', 'Note')], separators), result = layoutDocument(value, measurer)
  const boundaryPage = result.noteDecorations.find(fragment => fragment.kind === 'separator' && !fragment.lines.length && fragment.sourceBreaks?.length)
  assert.ok(boundaryPage, 'the production separator flow retains its authored boundary-only page')
  const plan = documentWatermarkPageAnchors(value, authorForPage(boundaryPage.page), result)
  const projection = plan.noteDecorationProjections[0].fragments.find(fragment => fragment.pageIndex === boundaryPage.page)
  assert.equal(projection.blockId, boundaryPage.sourceBreaks[0].blockId)
  assert.equal(projection.offset, 0)
})

test.each(['footnote', 'endnote'])('a %s body break uses the actual reference glyph page for PAGEREF arithmetic', kind => {
  const value = noteDocument(kind, [boundary('note-break', 'pageBreak'), paragraph('note-body', 'Author')])
  const result = layoutDocument(value, measurer)
  assert.equal(result.pages.length, 2)
  const plan = documentWatermarkPageAnchors(value, authorForPage(1), result), anchor = plan.anchors[0]
  assert.equal(anchor.owner, kind === 'footnote' ? 'footnotes' : 'endnotes')
  assert.equal(anchor.pageIndex, 1)
  assert.deepEqual(anchor.noteReferenceSource, { noteKind: kind, noteId: 'note', referenceBlockId: 'reference',
    referenceRunId: (kind === 'footnote' ? value.footnotes : value.endnotes).note.referenceRunId,
    sourcePageIndex: 0, sourcePageNumber: 1, physicalPageDelta: 1, pageNumberDelta: 1 })
  const stale = structuredClone(result)
  for (const content of stale.pageContent) for (const line of content.lines) line.glyphs = line.glyphs.filter(glyph => !glyph.note)
  assert.throws(() => documentWatermarkPageAnchors(value, authorForPage(1), stale), /引用字符/)
})

test.each(['footnote', 'endnote'])('a physical page occupied only by a %s continuation notice retains its invocation note', kind => {
  const notices = Array.from({ length: 20 }, (_, index) => paragraph(`notice-${index}`, `Notice ${index}`))
  const noteBlocks = Array.from({ length: 12 }, (_, index) => paragraph(`note-${index}`, `Note ${index}`))
  const value = noteDocument(kind, noteBlocks, [], notices), result = layoutDocument(value, measurer)
  const sourceBlocks = (kind === 'footnote' ? value.footnotes : value.endnotes).note.content.blocks
  const target = result.pages.find(page => result.noteDecorations.some(content => content.page === page.index && content.kind === 'continuationNotice')
    && result.pageContent[page.index].lines.length === 0 && !result.auxiliaryContent.some(content => content.page === page.index && content.lines.length))
  assert.ok(target, 'an oversized continuation notice must keep its complete physical tail')
  const plan = documentWatermarkPageAnchors(value, authorForPage(target.index), result), anchor = plan.anchors[0]
  assert.equal(anchor.noteDecorationSource.noteId, 'note')
  assert.equal(anchor.noteDecorationSource.decoration, 'continuationNotice')
  assert.ok(sourceBlocks.some(block => block.id === anchor.blockId))
  assert.deepEqual(plan.unprojectedPages, [])
})

test('inspection pages and stale source kinds, rows, column IDs and geometry are rejected', () => {
  const value = documentWith([columns()]), result = layoutDocument(value, measurer)
  assert.throws(() => documentWatermarkPageAnchors(value, authorForPage(1), { ...result,
    inspectionHost: { kind: 'noteDecoration', noteKind: 'footnote', decoration: 'separator' } }), /检查页/)
  for (const patch of [{ kind: 'code' }, { row: 1 }, { columnId: 'other' }, { consumedHeight: Number.NaN }, { rowHeight: -1 }, { y: Number.NaN }]) {
    const edited = structuredClone(result), source = edited.structureFragments.find(source => source.page === 1)
    Object.assign(source, patch)
    assert.throws(() => documentWatermarkStructurePageSource(value, edited, 1), /来源|游标/)
  }
  const broken = documentWith([boundary('break', 'pageBreak')]), breakResult = layoutDocument(broken, measurer)
  broken.blocks[0].type = 'divider'
  assert.throws(() => documentWatermarkBreakPageSource(broken, breakResult, 1), /不一致/)
})

test('an existing empty paragraph keeps its offset-zero text anchor ahead of later authored breaks', () => {
  const value = documentWith([paragraph('empty'), boundary('one', 'pageBreak'), boundary('two', 'pageBreak')])
  const result = layoutDocument(value, measurer), plan = documentWatermarkPageAnchors(value, authorForPage(0), result)
  assert.equal(result.lines[0].target.blockId, 'empty')
  assert.equal(result.lines[0].start, 0)
  assert.equal(plan.anchors[0].blockId, 'empty')
  assert.equal(plan.anchors[0].breakSource, undefined)
  assert.equal(plan.anchors[0].structureSource, undefined)
})
