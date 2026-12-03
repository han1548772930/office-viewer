import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, createTable } from '../src/features/document/model/document-model.ts'
import { createSheetWatermark } from '../src/features/sheet-watermark/sheet-watermark-model.ts'
import { documentWatermarkPageAnchors } from '../src/features/document/watermark/document-watermark-page-anchors.ts'
import { documentWatermarkSingleNativeControl, documentWatermarkTableHasSingleOwner } from '../src/features/document/watermark/document-watermark-native-owner.ts'
import { documentWatermarkTablePageContinuations } from '../src/features/document/watermark/document-watermark-table-flow.ts'

function fixture() {
  const model = createBlankDocument(), table = createTable(1, 2)
  table.rows[0].id = 'source-row'
  table.rows[0].cells[0].blocks = [{ ...createParagraph('Left source'), id: 'left' }]
  table.rows[0].cells[1].blocks = [{ ...createParagraph('Right source'), id: 'right' }]
  model.blocks = [{ ...createParagraph(), id: 'table', type: 'table', runs: [], metadata: { table } }]
  const page = index => ({ index, x: 0, y: index * 224, width: 360, height: 200, sectionId: 'first', pageNumber: index + 1,
    pageNumberStart: 1, isParityBlank: false })
  const fragment = { tableId: 'table', page: 1, x: 30, y: 254, width: 300, height: 100, depth: 0,
    continuedBefore: true, repeatedHeader: false,
    sourceContinuation: { row: 0, rowId: 'source-row', consumedHeight: 120,
      content: { complete: new Set(), started: new Set(['left', 'right']),
        paragraphs: new Map([['left', { offset: 2, lineIndex: 1 }], ['right', { offset: 2, lineIndex: 1 }]]), tables: new Map() } } }
  const line = { target: { blockId: 'table', cellBlockId: 'left' }, x: 30, y: 254, width: 100, height: 16, start: 2, end: 8, page: 1, glyphs: [] }
  const layout = { pages: [page(0), page(1)], pageContent: [{ lines: [], images: [], dividers: [] }, { lines: [line], images: [], dividers: [] }],
    tableFragments: [fragment], auxiliaryContent: [], pageHeaderFooters: [0, 1].map(page => ({ page, sectionId: 'first', headerStory: 'header', footerStory: 'footer' })) }
  const author = { version: 1, rules: [{ id: 'watermark', scope: { kind: 'pages', startPage: 2, endPage: 2 }, layer: 'behindText',
    watermark: createSheetWatermark('text', { content: 'Page watermark' }) }] }
  return { model, table, fragment, line, layout, author }
}

test.each([
  { type: 'richText', placement: 'cell', dataBinding: { xpath: '/data/name', storeItemID: 'data' } },
  { type: 'date', placement: 'cell', dateValue: '2026-12-03' },
  { type: 'picture', placement: 'cell' },
  { type: 'repeatingSection', placement: 'block', blockRange: { blockIds: ['right'] } },
])('a plain sibling anchor preserves the complete native %j owner through the conditional header', properties => {
  const { model, layout, author } = fixture()
  model.contentControls = [{ id: 'control', blockId: 'right', startOffset: 0, endOffset: 12, ...properties }]
  const before = structuredClone(model), plan = documentWatermarkPageAnchors(model, author, layout)
  assert.equal(plan.anchors.length, 1)
  assert.equal(plan.anchors[0].blockId, 'left')
  assert.equal(plan.anchors[0].offset, 2)
  assert.equal(plan.anchors[0].carrier, 'headerPageField')
  assert.equal(plan.anchors[0].headerStory, 'header')
  assert.equal(plan.anchors[0].tableContinuation.rowId, 'source-row')
  assert.deepEqual(plan.unprojectedPages, [])
  assert.deepEqual(model, before)
})

test('a normal table retains the physical continuation and an unrelated bound table does not change its carrier', () => {
  const { model, layout, author } = fixture(), other = createTable(1, 1)
  other.rows[0].cells[0].blocks[0].id = 'other-source'
  model.blocks.push({ ...createParagraph(), id: 'other-table', type: 'table', runs: [], metadata: { table: other } })
  model.contentControls = [{ id: 'other-control', type: 'richText', placement: 'cell', blockId: 'other-source', startOffset: 0, endOffset: 0,
    dataBinding: { xpath: '/other' } }]
  const plan = documentWatermarkPageAnchors(model, author, layout)
  assert.equal(documentWatermarkTableHasSingleOwner(model, 'table'), false)
  assert.equal(documentWatermarkTableHasSingleOwner(model, 'other-table'), true)
  assert.equal(plan.anchors[0].carrier, undefined)
  assert.equal(plan.anchors[0].tableContinuation.consumedHeight, 120)
})

test('a bound row wrapper and a nested table control are included in the outer table owner', () => {
  const { model, table } = fixture()
  model.contentControls = [{ id: 'row-control', type: 'richText', placement: 'row', blockId: 'right', startOffset: 0, endOffset: 12,
    tableRowRange: { tableId: 'table', rowIds: ['source-row'] }, dataBinding: { xpath: '/row' } }]
  assert.equal(documentWatermarkTableHasSingleOwner(model, 'table'), true)
  const nested = createTable(1, 1)
  nested.rows[0].cells[0].blocks[0].id = 'nested-source'
  table.rows[0].cells[1].blocks.push({ ...createParagraph(), id: 'nested-table', type: 'table', runs: [], metadata: { table: nested } })
  model.contentControls = [{ id: 'nested-control', type: 'checkbox', blockId: 'nested-source', startOffset: 0, endOffset: 0 }]
  assert.equal(documentWatermarkTableHasSingleOwner(model, 'table'), true)
})

test('native binding presence and a glossary object keep one owner even without a decoded xpath/gallery', () => {
  assert.equal(documentWatermarkSingleNativeControl({ type: 'richText', dataBinding: {} }), true)
  assert.equal(documentWatermarkSingleNativeControl({ type: 'docPartObj' }), true)
  assert.equal(documentWatermarkSingleNativeControl({ type: 'richText' }), false)
})

test('a continuation containing only row-height space retains its exact source row and consumption', () => {
  const { model, layout, author } = fixture()
  layout.pageContent[1].lines = []
  const before = structuredClone(model)
  const continuation = documentWatermarkTablePageContinuations(model, layout, 1)
  assert.equal(continuation.length, 1)
  assert.equal(continuation[0].lineTop, 30)
  assert.deepEqual(continuation[0].tableContinuation, { tableId: 'table', row: 0, rowId: 'source-row', consumedHeight: 120,
    complete: [], paragraphs: [{ blockId: 'left', offset: 2 }, { blockId: 'right', offset: 2 }], tables: [], repeatHeader: false })
  const plan = documentWatermarkPageAnchors(model, author, layout)
  assert.equal(plan.anchors.length, 1)
  assert.equal(plan.anchors[0].blockId, 'table')
  assert.equal(plan.anchors[0].blockKind, 'table')
  assert.equal(plan.anchors[0].offset, 0)
  assert.equal(plan.anchors[0].carrier, undefined)
  assert.deepEqual(plan.anchors[0].tableContinuation, continuation[0].tableContinuation)
  assert.deepEqual(plan.unprojectedPages, [])
  assert.deepEqual(model, before)
})

test('a textless bound-table page requests a conditional header with a real table cursor boundary', () => {
  const { model, layout, author } = fixture()
  layout.pageContent[1].lines = []
  model.contentControls = [{ id: 'bound', type: 'richText', placement: 'cell', blockId: 'right', startOffset: 0, endOffset: 12,
    dataBinding: { xpath: '/data' } }]
  const plan = documentWatermarkPageAnchors(model, author, layout), anchor = plan.anchors[0]
  assert.equal(anchor.blockId, 'table')
  assert.equal(anchor.blockKind, 'table')
  assert.equal(anchor.offset, 0)
  assert.equal(anchor.carrier, 'headerPageField')
  assert.equal(anchor.headerStory, 'header')
  assert.equal(anchor.tableContinuation.rowId, 'source-row')
  assert.equal(anchor.tableContinuation.consumedHeight, 120)
  assert.deepEqual(plan.unprojectedPages, [])
})

test.each(['footnote', 'endnote'])('a textless %s table uses its actual note source and excludes repeated header text', noteKind => {
  const { model, table, layout, fragment, line, author } = fixture(), host = { kind: 'note', noteKind, noteId: 'note' }
  const sourceBlocks = model.blocks, reference = createParagraph('Reference')
  const referenceRun = { ...createParagraph('1').runs[0], id: 'actual-reference-run', metadata: { note: { type: noteKind, noteId: 'note' } } }
  reference.runs.push(referenceRun)
  model.blocks = [reference]
  model[noteKind === 'footnote' ? 'footnotes' : 'endnotes'] = {
    note: { id: 'note', text: '', referenceBlockId: reference.id, referenceRunId: referenceRun.id,
      content: { runs: [], paragraphs: [], blocks: sourceBlocks } },
  }
  const header = createTable(1, 2).rows[0]
  header.id = 'header-row'
  header.cells[0].blocks = [{ ...createParagraph('Repeated header'), id: 'header-source' }]
  table.rows.unshift(header)
  fragment.sourceContinuation.row = 1
  layout.tableFragments = []
  layout.pageContent[1].lines = []
  layout.pageContent[0].lines = [{ ...line, page: 0, target: { blockId: reference.id }, start: 0,
    glyphs: [{ run: referenceRun, note: { role: 'reference', noteKind, noteId: 'note' } }] }]
  layout.auxiliaryContent = [{ page: 1, host, images: [], dividers: [],
    lines: [{ ...line, target: { blockId: 'table', cellBlockId: 'header-source' }, start: 0, repeatedHeader: true, host }],
    tableFragments: [{ ...fragment, host, repeatedHeader: true, y: 234 }, { ...fragment, host }] }]
  const before = structuredClone(model), plan = documentWatermarkPageAnchors(model, author, layout), anchor = plan.anchors[0]
  assert.equal(plan.anchors.length, 1)
  assert.equal(anchor.blockId, 'table')
  assert.equal(anchor.blockKind, 'table')
  assert.equal(anchor.owner, noteKind === 'footnote' ? 'footnotes' : 'endnotes')
  assert.equal(anchor.carrier, 'headerPageField')
  assert.equal(anchor.lineTop, 30)
  assert.equal(anchor.tableContinuation.row, 1)
  assert.equal(anchor.tableContinuation.rowId, 'source-row')
  assert.equal(anchor.tableContinuation.repeatHeader, true)
  assert.equal(anchor.noteReferenceSource.referenceRunId, referenceRun.id)
  assert.equal(anchor.noteReferenceSource.sourcePageIndex, 0)
  assert.equal(anchor.noteReferenceSource.physicalPageDelta, 1)
  assert.deepEqual(plan.unprojectedPages, [])
  assert.deepEqual(model, before)
})

test('another column of a table that started on this physical page does not introduce a physical cut', () => {
  const { model, layout, fragment } = fixture()
  layout.tableFragments = [{ ...fragment, continuedBefore: false, sourceContinuation: undefined }, { ...fragment, x: 200, y: 254 }]
  assert.deepEqual(documentWatermarkTablePageContinuations(model, layout, 1), [])
})

test('repeated headers and note hosts retain their own physical source cursor', () => {
  const { model, layout, fragment } = fixture(), host = { kind: 'note', noteKind: 'footnote', noteId: 'note' }
  layout.tableFragments = []
  layout.auxiliaryContent = [{ host, tableFragments: [{ ...fragment, host, repeatedHeader: true, y: 234 }, { ...fragment, host }] }]
  assert.deepEqual(documentWatermarkTablePageContinuations(model, layout, 1), [])
  const continuation = documentWatermarkTablePageContinuations(model, layout, 1, host)
  assert.equal(continuation.length, 1)
  assert.equal(continuation[0].tableContinuation.repeatHeader, true)
  assert.deepEqual(documentWatermarkTablePageContinuations(model, layout, 1, { ...host, noteId: 'other' }), [])
})

test('stale source rows and pages are rejected before a native source can be invented', () => {
  const { model, layout, fragment } = fixture()
  assert.throws(() => documentWatermarkTablePageContinuations(model, layout, 2), /物理页面/)
  fragment.sourceContinuation.rowId = ''
  assert.throws(() => documentWatermarkTablePageContinuations(model, layout, 1), /原始行游标/)
})

test('a native row projection also carries the unpainted physical tail without adding a watermark anchor', () => {
  const { model, layout, fragment, author } = fixture()
  layout.pageContent[1].lines = []
  layout.pages.push({ ...layout.pages[1], index: 2, y: 448, pageNumber: 3 })
  layout.pageContent.push({ lines: [], images: [], dividers: [] })
  layout.pageHeaderFooters.push({ ...layout.pageHeaderFooters[1], page: 2 })
  layout.tableFragments.push({ ...fragment, page: 2, y: 478,
    sourceContinuation: { ...fragment.sourceContinuation, consumedHeight: 240 } })
  const before = structuredClone(model), plan = documentWatermarkPageAnchors(model, author, layout)
  assert.deepEqual(plan.anchors.map(anchor => anchor.pageIndex), [1])
  assert.deepEqual(plan.flowCuts.map(cut => [cut.blockId, cut.pageIndex, cut.tableContinuation.consumedHeight]), [['table', 2, 240]])
  assert.equal(plan.flowCuts[0].ruleId, undefined)
  assert.deepEqual(model, before)
})
