import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, createRun } from '../src/features/document/model/document-model.ts'
import { projectDocumentStoryBlocks } from '../src/features/document/model/document-story-blocks.ts'
import { setDocumentImageAtom } from '../src/features/document/images/document-image-atom.ts'
import { setDocumentNoteSettings } from '../src/features/document/notes/document-note-settings.ts'
import { DocumentSectionFlow } from '../src/features/document/layout/document-section-flow.ts'
import { DocumentNoteStoryPagination } from '../src/features/document/layout/document-note-story-pagination.ts'
import { DocumentNoteDecorationLayout, createDocumentFlowResult } from '../src/features/document/layout/document-note-layout-common.ts'
import { appendFootnoteStoryDecoration } from '../src/features/document/layout/document-footnote-story-flow.ts'
import { documentLayoutAppendCheckpoint } from '../src/features/document/layout/document-layout-checkpoint.ts'
import { appendDocumentBlocks } from '../src/features/document/layout/document-block-layout.ts'

// Unrun implementation drafts: no browser, Office, type or performance acceptance.
const measurer = { measure: text => [...text].length * 10 }
const paragraph = (id, text = id, patch = {}) => {
  const block = { ...createParagraph(text), id }
  Object.assign(block.style, { spaceBefore: 0, spaceAfter: 0, lineHeight: 20, spacingRule: 'exact', wordWrap: true,
    widowControl: true, keepLines: false, keepNext: false, pageBreakBefore: false, ...patch })
  return block
}
const columns = (id, left, right = [paragraph(id + '-right', 'R')]) => ({ ...paragraph(id, ''), type: 'columns', runs: [],
  columns: { version: 1, layout: 'fixed', responsive: 'shrink', gap: 0, horizontalPadding: 0, minHeight: 1,
    columns: [{ id: id + '-a', widthRatio: 1, blocks: left }, { id: id + '-b', widthRatio: 1, blocks: right }] } })
const story = blocks => projectDocumentStoryBlocks({ blocks, runs: [], paragraphs: [] }, 'display').content
function setup({ widths = [80, 200], heights = [100], known = true, kind, continuationHeight = 20, noticeHeight = 20, pageColumns = 1 } = {}) {
  const value = createBlankDocument(); value.id = 'column-parent-replay'; value.blocks = []
  value.metadata.documentCompatibility = { version: 1, mode: 15 }
  value.page = { width: widths[0] + 40, height: heights[0] + 40, marginLeft: 20, marginRight: 20, marginTop: 20, marginBottom: 20 }
  if (kind) setDocumentNoteSettings(value, kind, { separator: story([paragraph('separator', 'S', { widowControl: false })]),
    continuationNotice: story([paragraph('notice', 'N', { lineHeight: noticeHeight, widowControl: false })]),
    continuationSeparator: story([paragraph('continuation', 'C', { lineHeight: continuationHeight, widowControl: false })]) })
  const base = new DocumentSectionFlow(value).page, committed = [], predicted = [], requests = []
  const frame = local => {
    const width = widths[Math.min(local, widths.length - 1)], height = heights[Math.min(local, heights.length - 1)], dy = local * 240
    return { ...base, index: local, y: base.y + dy, width: width + 40, height: height + 40,
      content: { ...base.content, y: base.content.y + dy, width, height }, columnCount: pageColumns, columnGap: 0,
      pageNumber: local + 1, sectionPageIndex: local }
  }
  const options = { pageFrame: local => { assert.equal(local, committed.length); committed.push(local); return frame(local) },
    ...(known ? { previewPageFrame: local => { predicted.push(local); return frame(local) } } : {}) }
  const flow = new DocumentSectionFlow(value, options), result = createDocumentFlowResult(flow), decorations = createDocumentFlowResult(flow)
  let pagination
  if (kind) {
    const layout = new DocumentNoteDecorationLayout(value, measurer)
    const append = (target, output, key) => kind === 'footnote' ? appendFootnoteStoryDecoration(layout, target, output, key, 'note')
      : layout.append(target, output, kind, key, 'first', 'note')
    pagination = new DocumentNoteStoryPagination([result], (target, key) => append(target, decorations, key))
    options.beforePageOverflow = target => pagination.beforePageOverflow(target)
    options.onPageStart = target => pagination.onPageStart(target)
    options.previewNextFrame = (target, request) => { requests.push({ page: target.page.index, cursor: request.cursor, afterContent: request.afterContent });
      return pagination.previewNextFrame(target, request, (branch, key) => append(branch, createDocumentFlowResult(branch), key)) }
    options.checkpoint = () => pagination.checkpoint(decorations)
  }
  return { value, options, flow, result, decorations, pagination, committed, predicted, requests }
}
const lines = (state, id = 'subject') => state.result.lines.filter(line => line.target.blockId === id)
const text = values => values.flatMap(line => line.glyphs).filter(glyph => !glyph.imageAtom).map(glyph => glyph.text).join('')
const address = line => [line.page, line.column, line.sectionFragment, line.x, line.y, line.width, line.start, line.end]
const output = state => ({ lines: state.result.lines.map(address), decorations: state.decorations.noteDecorations.map(item =>
  [item.page, item.kind, item.y, item.height, item.lines.map(address)]) })
const append = (state, blocks) => appendDocumentBlocks(blocks, state.flow, state.result, measurer, { balanceColumns: false })

test('unknown real destination reflows the unpublished predecessor from exact source without provider replay', () => {
  const state = setup({ known: false }), block = paragraph('subject', 'B'.repeat(56)), before = structuredClone(block)
  append(state, [block])
  assert.equal(lines(state).filter(line => line.page === 0).length, 4)
  assert.equal(lines(state).filter(line => line.page === 1).length, 2)
  assert.equal(text(lines(state)), 'B'.repeat(56)); assert.deepEqual(state.committed, [0, 1]); assert.deepEqual(block, before)
})

test('rollback keeps current physical identities and makes the allocated frame available to pure and real reflow', () => {
  const state = setup({ known: false }), page = state.flow.page, column = state.flow.column
  state.flow.consume(20)
  const checkpoint = state.flow.checkpoint(), before = structuredClone(state.flow.pages), cursor = state.flow.cursor
  assert.equal(state.flow.nextParagraphFrame(), undefined)
  state.flow.consume(40); state.flow.nextColumn(); state.flow.consume(20)
  assert.equal(checkpoint.discoveredFrames(), true); assert.equal(checkpoint.encounteredUnknown(), true)
  checkpoint.restore()
  assert.equal(state.flow.page, page); assert.equal(state.flow.column, column); assert.equal(state.flow.cursor, cursor)
  assert.deepEqual(state.flow.pages, before); assert.deepEqual(state.committed, [0, 1])
  const predicted = state.flow.nextParagraphFrame()
  assert.equal(predicted.column.width, 200); state.flow.nextColumn()
  assert.deepEqual(state.flow.column, predicted.column); assert.deepEqual(state.committed, [0, 1])
})

test('append checkpoints restore optional geometry and original array identities without changing earlier objects', () => {
  const state = setup(), existing = paragraph('existing', 'P')
  append(state, [existing])
  const array = state.result.lines, line = array[0], before = structuredClone(line), restore = documentLayoutAppendCheckpoint(state.result)
  append(state, [paragraph('later', 'L')]); state.result.structureFragments = []; state.result.diagnostics = [{ code: 'trial', message: 'trial' }]
  restore()
  assert.equal(state.result.lines, array); assert.equal(array.length, 1); assert.equal(array[0], line); assert.deepEqual(line, before)
  assert.equal(state.result.structureFragments, undefined); assert.equal(state.result.diagnostics, undefined)
})

test('unmanaged external transition hooks reject rollback and execute only along the actual finite route', () => {
  const state = setup({ known: false }); let transitions = 0
  state.options.beforePageOverflow = () => { transitions++ }
  assert.equal(state.flow.checkpoint(), undefined)
  append(state, [paragraph('subject', 'B'.repeat(56))])
  assert.equal(transitions, 1); assert.deepEqual(state.committed, [0, 1]); assert.equal(text(lines(state)), 'B'.repeat(56))
})

test('unknown multi-frame suffix reflow matches a pure provider for UTF16 source and a terminal inset', () => {
  const source = 'A😀B'.repeat(60), known = setup({ widths: [80, 120, 80, 200] }), unknown = setup({ widths: [80, 120, 80, 200], known: false })
  for (const state of [known, unknown]) appendDocumentBlocks([paragraph('subject', source)], state.flow, state.result, measurer,
    { balanceColumns: false, endInset: 15 })
  assert.deepEqual(lines(unknown).map(address), lines(known).map(address)); assert.equal(text(lines(unknown)), source)
  assert.equal(lines(unknown).at(-1).end, source.length)
  assert.deepEqual(unknown.committed, Array.from({ length: unknown.committed.length }, (_, index) => index))
})

test('paragraph rollback restores heading and floating-owner output instead of duplicating an earlier attempt', () => {
  const state = setup({ known: false }), block = { ...paragraph('subject', 'B'.repeat(56)), type: 'heading', level: 1 }, atom = createRun('')
  setDocumentImageAtom(atom, 'float', { src: 'data:image/png;base64,AA==', alt: 'Floating image', width: 10, height: 10, wrappingStyle: 'inFrontOfText',
    positionH: { relativeFrom: 1, posOffset: 0 }, positionV: { relativeFrom: 1, posOffset: 0 } })
  block.runs.unshift(atom); const before = structuredClone(block)
  append(state, [block])
  assert.equal(state.result.headings.filter(item => item.id === 'subject').length, 1)
  assert.equal(state.result.images.filter(item => item.blockId === 'float').length, 1)
  assert.equal(text(lines(state)), 'B'.repeat(56)); assert.deepEqual(block, before)
})

test('managed footnote and endnote rollback reproduces pure destination geometry without duplicate decorations', () => {
  for (const kind of ['footnote', 'endnote']) {
    const known = setup({ kind, continuationHeight: 70 }), unknown = setup({ kind, known: false, continuationHeight: 70 })
    for (const state of [known, unknown]) append(state, [paragraph('subject', 'B'.repeat(56))])
    assert.deepEqual(output(unknown), output(known)); assert.deepEqual([...unknown.pagination.noticePages], [...known.pagination.noticePages])
    assert.deepEqual([...unknown.pagination.separatorKinds], [...known.pagination.separatorKinds])
    assert.equal(text(lines(unknown)), 'B'.repeat(56)); assert.deepEqual(unknown.committed, Array.from({ length: unknown.committed.length }, (_, index) => index))
  }
})

test('independent child candidate endings reach the parent story and actual notices follow the placed fragment', () => {
  const state = setup({ kind: 'endnote', widths: [160, 400] }), group = columns('group', [paragraph('subject', 'B'.repeat(56))])
  append(state, [group])
  const first = lines(state).filter(line => line.page === 0), bottom = Math.max(...first.map(line => line.y + line.height))
  const notice = state.decorations.noteDecorations.find(item => item.kind === 'continuationNotice' && item.page === 0)
  assert.equal(first.length, 4); assert.equal(notice.y, bottom)
  assert.ok(state.requests.some(request => request.page === 0 && request.cursor === bottom && request.afterContent === true))
  assert.equal(text(lines(state)), 'B'.repeat(56)); assert.equal(text(lines(state, 'group-right')), 'R')
})

test('an unknown child destination rolls back parent notices and remaps reflowed source to parent frames', () => {
  const known = setup({ kind: 'endnote', widths: [160, 400] }), unknown = setup({ kind: 'endnote', widths: [160, 400], known: false })
  for (const state of [known, unknown]) append(state, [columns('group', [paragraph('subject', 'B'.repeat(56))])])
  assert.deepEqual(output(unknown), output(known)); assert.equal(text(lines(unknown)), 'B'.repeat(56))
  for (const line of unknown.result.lines) assert.ok(unknown.flow.pages.find(page => page.index === line.page).sections
    .some(section => section.fragment === line.sectionFragment && section.columns.some(column => column.index === line.column)))
  assert.deepEqual(unknown.committed, Array.from({ length: unknown.committed.length }, (_, index) => index))
})

test('nested independent columns preserve exact parent candidate Y through both projection levels', () => {
  const state = setup({ kind: 'endnote', widths: [320, 800] })
  const group = columns('outer', [columns('inner', [paragraph('subject', 'B'.repeat(56))])]), before = structuredClone(group)
  append(state, [group])
  const first = lines(state).filter(line => line.page === 0), bottom = Math.max(...first.map(line => line.y + line.height))
  assert.equal(first.length, 4)
  assert.equal(state.decorations.noteDecorations.find(item => item.kind === 'continuationNotice' && item.page === 0).y, bottom)
  assert.equal(text(lines(state)), 'B'.repeat(56)); assert.deepEqual(group, before)
})

test('same physical page child frames retain local sequence and do not allocate an extra parent page', () => {
  const state = setup({ widths: [560], pageColumns: 2 }), group = columns('group', [paragraph('subject', 'B'.repeat(84))])
  append(state, [group])
  assert.equal(text(lines(state)), 'B'.repeat(84)); assert.deepEqual(state.committed, [0])
  assert.equal(new Set(lines(state).map(line => line.column)).size, 2)
  assert.ok(state.result.containers.filter(item => item.blockId === 'group').every(item => item.page === 0))
})

test('later siblings and following continuation content cannot overlap a full-width notice', () => {
  const state = setup({ kind: 'endnote', widths: [160, 400] })
  append(state, [columns('group', [paragraph('subject', 'B'.repeat(56))], [paragraph('sibling', 'S'.repeat(80))])])
  const notices = state.decorations.noteDecorations.filter(item => item.kind === 'continuationNotice')
  for (const notice of notices) for (const line of state.result.lines.filter(line => line.page === notice.page))
    assert.ok(line.y + line.height <= notice.y + 1e-6 || line.y >= notice.y + notice.height - 1e-6)
  assert.equal(text(lines(state)), 'B'.repeat(56)); assert.equal(text(lines(state, 'sibling')), 'S'.repeat(80))
})

test('an authored break in a footnote sibling reserves the tallest sibling before the full-width notice', () => {
  for (const hardBreak of [false, true]) {
    const state = setup({ kind: 'footnote', widths: [160], heights: [120] })
    const left = [paragraph('before-break', 'L'),
      ...(hardBreak ? [{ ...paragraph('explicit-break', ''), type: 'pageBreak', runs: [] }] : []),
      paragraph('after-break', 'A', { pageBreakBefore: !hardBreak })]
    const right = ['R', 'S', 'T'].map((value, index) => paragraph('right-' + index, value))
    const group = columns('note-columns', left, right), before = structuredClone(group)
    state.pagination.appendInitialSeparator(state.flow)
    append(state, [group])

    const opening = lines(state, 'before-break')[0], following = lines(state, 'after-break')[0]
    const siblings = right.flatMap(block => lines(state, block.id))
    assert.equal(text(siblings), 'RST'); assert.ok(siblings.every(line => line.page === opening.page))
    assert.ok(siblings.every(line => line.x > opening.x))
    assert.equal(following.page, opening.page + 1); assert.equal(text([opening, following]), 'LA')
    const notices = state.decorations.noteDecorations.filter(content => content.kind === 'continuationNotice')
    assert.equal(notices.length, 1); assert.equal(notices[0].page, opening.page)
    assert.equal(notices[0].y, Math.max(...[opening, ...siblings].map(line => line.y + line.height)))
    assert.equal(notices[0].width, state.flow.pages[0].content.width)
    const separator = state.decorations.noteDecorations.find(content => content.kind === 'continuationSeparator')
    assert.equal(separator.page, following.page); assert.ok(separator.y + separator.height <= following.y + 1e-6)
    assert.deepEqual(state.committed, [0, 1]); assert.deepEqual(group, before)
  }
})

test('a provider failure restores managed paragraph geometry and output while preserving the actual error', () => {
  const state = setup({ known: false }), before = structuredClone(state.flow.pages), cursor = state.flow.cursor, fault = new Error('missing external frame')
  state.options.pageFrame = () => { throw fault }
  assert.throws(() => append(state, [paragraph('subject', 'B'.repeat(56))]), error => error === fault)
  assert.deepEqual(state.flow.pages, before); assert.equal(state.flow.cursor, cursor); assert.equal(state.result.lines.length, 0)
})

test('same-width siblings and a paragraph already fitting the initial frame perform no extra provider commit', () => {
  const state = setup({ known: false, widths: [160] })
  append(state, [columns('group', [paragraph('subject', 'B'.repeat(16))])])
  assert.equal(text(lines(state)), 'B'.repeat(16)); assert.equal(text(lines(state, 'group-right')), 'R')
  assert.deepEqual(state.committed, [0]); assert.equal(state.result.containers.filter(item => item.blockId === 'group').length, 1)
})
