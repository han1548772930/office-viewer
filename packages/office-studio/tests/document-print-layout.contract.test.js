// Deferred model/layout/page targets/scene/output-task contracts. No execution.
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph } from '../src/features/document/model/document-model.ts'
import { layoutDocument } from '../src/features/document/layout/document-layout.ts'
import { sceneFromDocument } from '../src/features/document/rendering/document-scene.ts'
import { normalizeDocumentPrintSettings, assertDocumentPrintTask, waitForDocumentPrint } from '../src/features/document/printing/document-print-task.ts'
import { documentPrintImageSources, selectDocumentPrintPages } from '../src/features/document/printing/document-print-preparation.ts'
import { documentPrintPageTargets, assertDocumentPrintPages } from '../src/features/document/printing/document-print-permissions.ts'
import { documentWatermarkPageAnchors } from '../src/features/document/watermark/document-watermark-page-anchors.ts'
import { createSheetWatermark } from '../src/features/sheet-watermark/sheet-watermark-model.ts'
import { applyImportedDocumentWatermark } from '../src/parser/documentWatermarks.ts'

const measurer = { measure: text => [...text].length * 8 }, context = { documentId: 'print-layout', userId: 'editor' }
const copy = value => structuredClone(value)
function fixture() {
  const model = createBlankDocument(); model.id = context.documentId
  model.page = { width: 360, height: 200, marginTop: 25, marginBottom: 25, marginLeft: 25, marginRight: 25 }
  const body = createParagraph('A😀 current '.repeat(100)); body.id = 'body'
  model.blocks = [body, { ...createParagraph(), type: 'sectionBreak', id: 'second', runs: [], sectionBreak: { type: 'nextPage', setup: { pageNumberStart: 1, width: 420, height: 240 } } }, { ...createParagraph('Tail'), id: 'tail' }]
  return model
}
const author = scope => ({ version: 1, rules: [{ id: 'author', scope, layer: 'behindText', watermark: createSheetWatermark('text', { content: '作者水印' }) }] })

test.each([{ scope: 'pages', startPage: 0 }, { startPage: 2.5 }, { endPage: 40001 }, { startPage: 3, endPage: 2 }, { copies: 0 }, { copies: 1000 }, { dpr: 1.5 }, { color: 'sepia' }])('invalid print settings %j cannot enter a page job', patch => {
  assert.throws(() => normalizeDocumentPrintSettings(patch))
})
test('print settings descriptor validation rejects getters without invoking them and unknown fields are explicit', () => {
  let reads = 0; const input = {}
  Object.defineProperty(input, 'scope', { enumerable: true, get() { reads++; return 'all' } })
  assert.throws(() => normalizeDocumentPrintSettings(input)); assert.equal(reads, 0)
  assert.throws(() => normalizeDocumentPrintSettings({ native: true }))
})
test('physical current/range/reverse order is independent from section logical PAGE reset and preserves real paper geometry', () => {
  const model = fixture(), layout = layoutDocument(model, measurer), last = layout.pages.at(-1)
  assert.ok(layout.pages.length > 2); assert.equal(last.pageNumber, 1)
  const pages = selectDocumentPrintPages(layout, normalizeDocumentPrintSettings({ scope: 'pages', startPage: 2, endPage: 3, reverse: true }))
  assert.deepEqual(pages.map(page => page.index), [2, 1])
  assert.deepEqual(selectDocumentPrintPages(layout, normalizeDocumentPrintSettings({ scope: 'current', currentPage: last.index + 1 })).map(page => page.index), [last.index])
  assert.equal(last.width, 420); assert.equal(last.height, 240)
  assert.throws(() => selectDocumentPrintPages(layout, normalizeDocumentPrintSettings({ scope: 'pages', startPage: 1, endPage: 40000 })))
})
test('custom ranges use physical page order and merge singles, descending ranges, overlap and open ends', () => {
  const pages = Array.from({ length: 7 }, (_, index) => ({ index, pageNumber: index % 3 + 1 }))
  const layout = { pages }
  const settings = normalizeDocumentPrintSettings({ scope: 'custom', pageRanges: '7, 4-3，2, -2, 6-, 7' })
  assert.deepEqual(selectDocumentPrintPages(layout, settings), [pages[0], pages[1], pages[2], pages[3], pages[5], pages[6]])
  assert.deepEqual(selectDocumentPrintPages(layout, { ...settings, reverse: true }).map(page => page.index), [6, 5, 3, 2, 1, 0])
  assert.deepEqual(layout.pages.map(page => page.index), [0, 1, 2, 3, 4, 5, 6])
})
test.each([undefined, null, '', '-', '0', '1,,3', '1--3', '1-2-3', '2.5', '1e2', '2 4', '1-40001'])('invalid custom range %j stops before page selection', pageRanges => {
  const options = pageRanges === undefined ? { scope: 'custom' } : { scope: 'custom', pageRanges }
  assert.throws(() => normalizeDocumentPrintSettings(options), { code: 'DOC_PRINT_INVALID_RANGE' })
})
test('physical range bounds and the output budget apply before repeated copies render', () => {
  const layout = { pages: Array.from({ length: 41 }, (_, index) => ({ index })) }
  const repeated = Array.from({ length: 1_000 }, () => '1-40').join(',')
  const select = (pageRanges, copies = 1) => selectDocumentPrintPages(layout, normalizeDocumentPrintSettings({ scope: 'custom', pageRanges, copies }))
  assert.equal(select(repeated, 999).length, 40, 'copies count unique selected pages')
  assert.throws(() => select(`${repeated},41`, 999), { code: 'DOC_PRINT_PAGE_LIMIT' })
  for (const pageRanges of ['1,42', '1-42', '42-']) assert.throws(() => select(pageRanges), { code: 'DOC_PRINT_PAGE_RANGE' })
  assert.throws(() => normalizeDocumentPrintSettings({ scope: 'custom', pageRanges: '42' }, layout.pages.length), { code: 'DOC_PRINT_PAGE_RANGE' })
  assert.throws(() => normalizeDocumentPrintSettings({ scope: 'all', pageRanges: '1' }), { code: 'DOC_PRINT_INVALID_RANGE' })
  assert.throws(() => select('1,'.repeat(40_000) + '1'), { code: 'DOC_PRINT_INVALID_RANGE' })
})
test('selected print pages collect source body, inherited story and author targets before rendering', () => {
  const model = fixture(); model.watermark = author({ kind: 'document' })
  const blank = { header: 'Shared', footer: 'Footer', firstPageHeader: '', firstPageFooter: '', evenPageHeader: '', evenPageFooter: '', differentFirstPage: false, differentOddEven: false, linkToPrevious: false }
  model.sectionHeaderFooters = { first: blank, second: { ...blank, linkToPrevious: true } }
  const layout = layoutDocument(model, measurer), page = layout.pages.at(-1), targets = documentPrintPageTargets(model, layout, page)
  for (const id of ['second', 'first']) assert.ok(targets.some(target => target.scope === 'section' && target.id === id))
  for (const id of ['first:header', 'second:header', 'watermark:author']) assert.ok(targets.some(target => target.scope === 'entity' && target.id === id))
  model.permissionRules = [{ id: 'hidden-header', scope: 'entity', targetId: 'first:header', action: 'view', effect: 'deny', userIds: [] }]
  assert.throws(() => assertDocumentPrintPages(model, layout, [page], context))
})
test('print permission remains independent from export and scoped view denial stops page output', () => {
  const model = fixture(), layout = layoutDocument(model, measurer)
  model.permissionRules = [{ id: 'no-export', scope: 'document', action: 'export', effect: 'deny', userIds: [] }]
  assert.doesNotThrow(() => assertDocumentPrintPages(model, layout, [layout.pages[0]], context))
  assert.throws(() => assertDocumentPrintPages(model, layout, [layout.pages[0]], context, 'export'), /export permission denied/)
  model.permissionRules = [{ id: 'no-print', scope: 'document', action: 'print', effect: 'deny', userIds: [] }]
  assert.throws(() => assertDocumentPrintPages(model, layout, [layout.pages[0]], context), /print permission denied/)
  assert.doesNotThrow(() => assertDocumentPrintPages(model, layout, [layout.pages[0]], context, 'export'))
  model.permissionRules = [{ id: 'hidden-body', scope: 'paragraph', targetId: 'body', action: 'view', effect: 'deny', userIds: [] }]
  for (const action of ['print', 'export']) assert.throws(() => assertDocumentPrintPages(model, layout, [layout.pages[0]], context, action), /view permission denied/)
})
test('print scene reuses content and page-watermark ordering without selection/caret/page shadow', () => {
  const model = fixture(), layout = layoutDocument(model, measurer), page = layout.pages[0], back = {}, front = {}, point = { blockId: 'body', offset: 0 }
  const scene = sceneFromDocument(model, layout, { width: page.width, height: page.height, scrollLeft: page.x, scrollTop: page.y, zoom: 100 }, {
    printing: true, selection: { anchor: point, focus: point }, focused: false, caretVisible: false, composing: false, images: new Map(), authorWatermarks: new Map([[0, [
      { id: 'back', layer: 'behindText', source: back, sourceVersion: 1 }, { id: 'front', layer: 'inFrontOfText', source: front, sourceVersion: 2 }]]]) })
  const text = scene.commands.findIndex(command => command.kind === 'text')
  assert.ok(scene.commands.findIndex(command => command.source === back) < text); assert.ok(scene.commands.findIndex(command => command.source === front) > text)
  assert.equal(scene.commands.some(command => command.fill === '#dce1e8' || command.color === '#24569c' || command.stroke === '#d9dfe7'), false)
  assert.deepEqual(scene.commands[0], { kind: 'rect', x: 0, y: 0, width: page.width, height: page.height, fill: '#ffffff' })
})
test('physical projections use real paragraph boundaries on every continuation page', () => {
  const model = fixture(), layout = layoutDocument(model, measurer), source = copy(model), authored = author({ kind: 'pages', startPage: 1, endPage: 3 })
  const plan = documentWatermarkPageAnchors(model, authored, layout)
  assert.deepEqual(plan.anchors.map(anchor => anchor.pageIndex), [0, 1, 2]); assert.deepEqual(plan.unprojectedPages, [])
  for (const anchor of plan.anchors) {
    assert.equal(anchor.blockId, 'body'); assert.equal(anchor.owner, 'document')
    const line = layout.pageContent[anchor.pageIndex].lines.find(line => !line.repeatedHeader)
    assert.equal(anchor.offset, line.start); assert.equal(anchor.width, layout.pages[anchor.pageIndex].width)
  }
  assert.deepEqual(model, source)
})
test('physical parity blank pages remain explicit projection gaps instead of acquiring fabricated text anchors', () => {
  const model = fixture()
  model.blocks[0].runs = [{ ...model.blocks[0].runs[0], text: 'Before' }]
  model.blocks[1].sectionBreak.type = 'oddPage'
  delete model.blocks[1].sectionBreak.setup.pageNumberStart
  const layout = layoutDocument(model, measurer), blank = layout.pages[1], following = layout.pages[2]
  assert.equal(blank.isParityBlank, true)
  assert.equal(blank.sectionId, 'second'); assert.equal(following.sectionId, 'second')
  assert.equal(layout.pageContent[1].lines.length, 0)
  const plan = documentWatermarkPageAnchors(model, author({ kind: 'pages', startPage: 2, endPage: 2 }), layout)
  assert.deepEqual(plan.anchors, []); assert.deepEqual(plan.unprojectedPages, [])
  assert.deepEqual(plan.blankPages, [{ ruleId: 'author', pageIndex: blank.index, sectionId: blank.sectionId,
    width: blank.width, height: blank.height, pageNumber: blank.pageNumber, followingPageNumber: following.pageNumber }])
})
test('print waits reject stale/aborted/over-budget ownership and release cancellation without waiting for the underlying operation', async () => {
  assert.throws(() => assertDocumentPrintTask({ isCurrent: () => false })); assert.throws(() => assertDocumentPrintTask({ maxWorkingBytes: 1 }))
  const controller = new AbortController(), waiting = waitForDocumentPrint(new Promise(() => {}), { signal: controller.signal, deadline: performance.now() + 1000 })
  controller.abort(); await assert.rejects(waiting, error => error.code === 'CANCELLED')
})
test('only verified native story associations restore original links and malformed indices cannot partly apply author data', () => {
  const model = fixture(), input = { version: 1, author: author({ kind: 'document' }), projections: [], storyLinks: [{ sectionIndex: 1, story: 'header', linkedToPrevious: true }] }
  applyImportedDocumentWatermark(model, input); assert.equal(model.sectionHeaderFooters.second.storyLinkToPrevious.header, true)
  const before = copy(model); input.storyLinks[0].sectionIndex = 900
  assert.throws(() => applyImportedDocumentWatermark(model, input)); assert.deepEqual(model, before)
})


test('print and export cover both ancestors of a visible image and skip requests for a hidden group', () => {
  const model = fixture(), layout = layoutDocument(model, measurer), page = layout.pages[0]
  const frame = { width: 20, height: 20, matrix: { a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 } }
  model.drawingState = { version: 1, revision: 1, rootOrder: [{ kind: 'group', id: 'outer' }], groups: [
    { id: 'outer', members: [{ kind: 'group', id: 'inner' }], frame },
    { id: 'inner', members: [{ kind: 'image', id: 'photo' }], frame },
  ] }
  layout.pageContent[0].images.push({ page: 0, blockId: 'photo', src: 'group-source' })
  layout.pageContent[1].images.push({ page: 1, blockId: 'elsewhere', src: 'other-page' })
  const sources = () => [...documentPrintImageSources(model, layout, [page])]
  assert.deepEqual(sources(), ['group-source'])
  for (const targetId of ['outer', 'inner']) {
    model.permissionRules = [{ id: 'deny-group', scope: 'entity', targetId, action: 'view', effect: 'deny', userIds: [] }]
    for (const action of ['print', 'export']) assert.throws(() => assertDocumentPrintPages(model, layout, [page], context, action), { code: 'DOCUMENT_PERMISSION_DENIED' })
  }
  model.drawingState.groups[0].visible = false
  assert.deepEqual(sources(), [])
  assert.doesNotThrow(() => assertDocumentPrintPages(model, layout, [page], context))
  layout.pageContent[0].images.push({ page: 0, blockId: 'visible-copy', src: 'group-source' })
  assert.deepEqual(sources(), ['group-source'])
})

test('a standalone continuation notice requires access to the decoration and its source note', () => {
  const model = fixture(), layout = layoutDocument(model, measurer)
  model.footnotes = { fn: { id: 'fn', text: 'continued' } }
  layout.noteDecorations = [{ page: 0, kind: 'continuationNotice', noteKind: 'footnote', sourceNoteId: 'fn', lines: [], cells: [], images: [], dividers: [], tableFragments: [] }]
  for (const targetId of ['noteDecoration:footnote:continuationNotice:active', 'footnote:fn']) {
    model.permissionRules = [{ id: 'deny-note', scope: 'entity', targetId, action: 'view', effect: 'deny', userIds: [] }]
    assert.throws(() => assertDocumentPrintPages(model, layout, [layout.pages[0]], context), { code: 'DOCUMENT_PERMISSION_DENIED' })
    assert.doesNotThrow(() => assertDocumentPrintPages(model, layout, [layout.pages[1]], context))
  }
})
