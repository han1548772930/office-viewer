import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, runText } from '../src/features/document/model/document-model.ts'
import { projectDocumentStoryBlocks } from '../src/features/document/model/document-story-blocks.ts'
import { insertDocumentNote } from '../src/features/document/notes/document-note-editing.ts'
import { setDocumentNoteSettings } from '../src/features/document/notes/document-note-settings.ts'
import { resolveDocumentNoteLabels } from '../src/features/document/notes/document-note-numbering.ts'
import { DocumentSectionFlow } from '../src/features/document/layout/document-section-flow.ts'
import { DocumentEndnoteLayout } from '../src/features/document/layout/document-endnote-layout.ts'
import { layoutDocumentFootnotes } from '../src/features/document/layout/document-footnote-layout.ts'
import { createDocumentFlowResult, DocumentNoteDecorationLayout } from '../src/features/document/layout/document-note-layout-common.ts'
import { appendDocumentBlocks } from '../src/features/document/layout/document-block-layout.ts'

// Unrun implementation drafts. Dynamic decoration behavior still requires runtime/Office acceptance.
const measurer = { measure: text => [...text].length * 10 }
function paragraph(id, text, patch = {}) {
  const block = { ...createParagraph(text), id }
  Object.assign(block.style, { spaceBefore: 0, spaceAfter: 0, lineHeight: 20, spacingRule: 'exact', wordWrap: true,
    widowControl: true, keepLines: false, keepNext: false, pageBreakBefore: false, ...patch })
  return block
}
const story = blocks => projectDocumentStoryBlocks({ blocks, runs: [], paragraphs: [] }, 'display').content
function fixture(kind, options = {}) {
  const value = createBlankDocument(); value.id = 'dynamic-note-decoration'
  value.metadata.documentCompatibility = { version: 1, mode: 15 }
  value.page = { width: 360, height: 140, marginLeft: 20, marginRight: 20, marginTop: 20, marginBottom: 20 }
  value.blocks = [paragraph('reference', 'R'), { ...paragraph('narrow', ''), type: 'sectionBreak', runs: [],
    sectionBreak: { type: 'continuous', setup: { marginLeft: 140, marginRight: 140, columnCount: 1, columnGap: 0 } } }]
  const point = { blockId: 'reference', offset: 1 }
  insertDocumentNote(value, { anchor: point, focus: point }, kind, { noteId: 'note', showBodyReference: false,
    content: story([paragraph('subject', options.note ?? 'B'.repeat(160))]) })
  setDocumentNoteSettings(value, kind, { separator: story([paragraph('separator', options.separator ?? 'S')]),
    continuationSeparator: story([paragraph('continuation', options.continuation ?? 'C'.repeat(48))]),
    continuationNotice: story([paragraph('notice', options.notice ?? 'N')]), ...(kind === 'footnote' ? { columnCount: 1 } : {}) })
  return value
}
function bodyFlow(value, used = 20, options = {}) {
  const flow = new DocumentSectionFlow(value, options)
  flow.consume(used); flow.startSection('narrow', 'continuous')
  assert.equal(flow.pages.length, 1); assert.equal(flow.page.content.width, 320)
  assert.equal(flow.previewPhysicalPage(1).content.width, 80)
  return flow
}
const notes = (result, id = 'note') => result.auxiliaryContent.filter(content => content.host.kind === 'note' && content.host.noteId === id)
const allLines = contents => contents.flatMap(content => content.lines).filter(line => !line.repeatedHeader)
const text = lines => lines.flatMap(line => line.glyphs).map(glyph => glyph.text).join('')
function assertComplete(blocks, contents) {
  for (const block of blocks) {
    const lines = allLines(contents).filter(line => line.target.blockId === block.id).sort((a, b) => a.start - b.start)
    assert.ok(lines.length, block.id + ' must have real output')
    let offset = 0
    for (const line of lines) { assert.equal(line.start, offset, block.id + ' has no lost or repeated source'); offset = line.end }
    assert.equal(offset, runText(block.runs).length); assert.equal(text(lines), runText(block.runs))
  }
}
function invocations(result, kind) {
  const groups = []
  for (const content of result.noteDecorations.filter(content => content.kind === kind)) {
    if (!content.continuedBefore) groups.push([])
    assert.ok(groups.length); groups.at(-1).push(content)
  }
  return groups
}
function assertVisible(contents, pages) {
  for (const line of allLines(contents)) {
    const page = pages[line.page]
    assert.ok(line.y >= page.content.y - 1e-6 && line.y + line.height <= page.content.y + page.content.height + 1e-6)
    if (line.clip) assert.ok(line.y >= line.clip.y - 1e-6 && line.y + line.height <= line.clip.y + line.clip.height + 1e-6)
  }
}
function endnotes(value, options = {}) {
  const flow = bodyFlow(value, options.used ?? 20, options.flow), result = createDocumentFlowResult(flow)
  const decoration = new DocumentNoteDecorationLayout(value, measurer), labels = resolveDocumentNoteLabels(value)
  const layout = new DocumentEndnoteLayout(value, measurer, labels, {}, decoration, new Set([0]))
  options.setup?.(flow, result)
  layout.finishSection(flow, result, 'narrow', true)
  return { flow, result, layout }
}

test('an undefined auxiliary prefix suspends pure prediction without running the actual transition', () => {
  const value = fixture('endnote'), flow = bodyFlow(value); let calls = 0
  flow.beginAuxiliarySegment({ previewPrefixHeight: () => undefined, onPageStart: () => { calls++ } })
  const before = structuredClone(flow.pages), cursor = flow.cursor, section = flow.section
  assert.equal(flow.nextParagraphFrame(), undefined); assert.equal(calls, 0)
  assert.deepEqual(flow.pages, before); assert.equal(flow.cursor, cursor); assert.equal(flow.section, section)
  flow.nextColumn(); assert.equal(calls, 1)
})

test('a bounded endnote switches at the narrow physical destination and preserves every note and separator source span', () => {
  const value = fixture('endnote'), before = structuredClone(value), { flow, result } = endnotes(value)
  assertComplete(value.endnotes.note.content.blocks, notes(result))
  assert.ok(notes(result).some(content => content.page === 0)); assert.ok(notes(result).some(content => content.page > 1))
  const groups = invocations(result, 'continuationSeparator')
  assert.ok(groups.some(group => group.length > 1))
  for (const group of groups) assertComplete(value.noteSettings.endnote.continuationSeparator.blocks, group)
  assertVisible([...notes(result), ...result.noteDecorations], flow.pages)
  assert.ok(result.diagnostics.some(diagnostic => diagnostic.code === 'DOCUMENT_NOTE_DECORATION_PAGINATED'))
  assert.deepEqual(value, before)
})

test('prediction follows a bounded-to-story continuation without publishing decoration rows or adding physical pages', () => {
  const value = fixture('endnote'); let resolved = 0
  const { result } = endnotes(value, { setup: (flow, result) => {
    const original = flow.nextParagraphFrame.bind(flow)
    flow.nextParagraphFrame = request => {
      const before = structuredClone(flow.pages), cursor = flow.cursor, count = result.noteDecorations.length, next = original(request)
      if (flow.page.index === 0 && next) resolved++
      assert.deepEqual(flow.pages, before); assert.equal(flow.cursor, cursor); assert.equal(result.noteDecorations.length, count)
      return next
    }
  } })
  assert.ok(resolved > 0); assertComplete(value.endnotes.note.content.blocks, notes(result))
})

test('moving the first endnote to a narrow page paginates its initial separator without inventing a continuation', () => {
  const value = fixture('endnote', { note: 'B', separator: 'S'.repeat(48), continuation: 'C' }), before = structuredClone(value)
  const { flow, result } = endnotes(value, { used: 80 })
  const groups = invocations(result, 'separator')
  assert.equal(groups.length, 1); assert.ok(groups[0].length > 1)
  assertComplete(value.noteSettings.endnote.separator.blocks, groups[0]); assertComplete(value.endnotes.note.content.blocks, notes(result))
  assert.equal(invocations(result, 'continuationSeparator').length, 0)
  assertVisible([...notes(result), ...result.noteDecorations], flow.pages); assert.deepEqual(value, before)
})

test('a notice that becomes oversized on the destination also enters real story pagination', () => {
  const value = fixture('endnote', { continuation: 'C', notice: 'N'.repeat(48) })
  value.endnotes.note.content.blocks[0].style.widowControl = false
  const sourceBefore = structuredClone(value), { flow, result, layout } = endnotes(value)
  const groups = invocations(result, 'continuationNotice')
  assert.ok(groups.some(group => group.length > 1)); assert.ok(layout.noticePages.size > 1)
  for (const group of groups) assertComplete(value.noteSettings.endnote.continuationNotice.blocks, group)
  assertComplete(value.endnotes.note.content.blocks, notes(result)); assertVisible([...notes(result), ...result.noteDecorations], flow.pages)
  assert.deepEqual(value, sourceBefore)
})

test('body footnote reservations participate in the switch without counting the endnote notice twice', () => {
  const value = fixture('endnote', { continuation: 'C'.repeat(24) }), decoration = new DocumentNoteDecorationLayout(value, measurer)
  const reservations = new Map([[1, 40]])
  assert.equal(decoration.requiresPagination('endnote', 80, 'narrow', 100), false)
  assert.equal(decoration.requiresPagination('endnote', 80, 'narrow', 60), true)
  const { flow, result } = endnotes(value, { flow: { reservedPageBottom: reservations } })
  assert.equal(flow.pageContentCapacity(flow.pages[1]), 60)
  assertComplete(value.endnotes.note.content.blocks, notes(result))
  assert.ok(result.diagnostics.some(diagnostic => diagnostic.code === 'DOCUMENT_NOTE_DECORATION_PAGINATED'))
  for (const line of allLines(result.noteDecorations).filter(line => line.page === 1)) {
    assert.ok(line.y + line.height <= flow.pages[1].content.y + 60 + 1e-6)
  }
})

test('a short bounded endnote finishes without committing or publishing the predicted stateful destination', () => {
  const value = fixture('endnote', { note: 'B' }), before = structuredClone(value), { flow, result } = endnotes(value)
  assert.equal(flow.pages.length, 1); assert.equal(invocations(result, 'separator').length, 1)
  assert.equal(invocations(result, 'continuationSeparator').length, 0); assert.equal(invocations(result, 'continuationNotice').length, 0)
  assert.equal(result.diagnostics?.some(diagnostic => diagnostic.code === 'DOCUMENT_NOTE_DECORATION_PAGINATED') ?? false, false)
  assertComplete(value.endnotes.note.content.blocks, notes(result)); assert.deepEqual(value, before)
})

test('footnotes preflight the narrower future page of a continuous section before selecting the bounded host', () => {
  const value = fixture('footnote'), before = structuredClone(value), flow = bodyFlow(value), result = createDocumentFlowResult(flow)
  const output = layoutDocumentFootnotes(value, flow, result, measurer, resolveDocumentNoteLabels(value), {}, new Map([['footnote:note', 0]]),
    new DocumentNoteDecorationLayout(value, measurer), new Set(), new Map())
  assert.ok(flow.pages.length > 1); assert.equal(flow.pages[1].content.width, 80)
  assertComplete(value.footnotes.note.content.blocks, notes(result))
  const groups = invocations(result, 'continuationSeparator')
  assert.ok(groups.some(group => group.length > 1))
  for (const group of groups) assertComplete(value.noteSettings.footnote.continuationSeparator.blocks, group)
  assertVisible([...notes(result), ...result.noteDecorations], flow.pages)
  for (const page of new Set([...notes(result), ...result.noteDecorations].map(content => content.page))) assert.ok(output.reservations.get(page) > 0)
  assert.deepEqual(value, before)
})

test('conservative footnote story selection does not materialize an unused narrow page for a short note', () => {
  const value = fixture('footnote', { note: 'B' }), flow = bodyFlow(value), result = createDocumentFlowResult(flow)
  const pages = structuredClone(flow.pages), cursor = flow.cursor
  layoutDocumentFootnotes(value, flow, result, measurer, resolveDocumentNoteLabels(value), {}, new Map([['footnote:note', 0]]),
    new DocumentNoteDecorationLayout(value, measurer), new Set(), new Map())
  assert.deepEqual(flow.pages, pages); assert.equal(flow.cursor, cursor); assertComplete(value.footnotes.note.content.blocks, notes(result))
  assert.equal(invocations(result, 'continuationSeparator').length, 0)
})

test('body content after a dynamically paginated endnote resumes below all real note and decoration output', () => {
  const value = fixture('endnote'), { flow, result } = endnotes(value)
  const preceding = allLines([...notes(result), ...result.noteDecorations]).sort((a, b) => a.page - b.page || a.y - b.y).at(-1)
  appendDocumentBlocks([paragraph('after', 'Z')], flow, result, measurer, { balanceColumns: false })
  const after = result.lines.find(line => line.target.blockId === 'after')
  assert.ok(after.page > preceding.page || after.page === preceding.page && after.y >= preceding.y + preceding.height - 1e-6)
  assert.equal(flow.location.sectionId, 'narrow'); assert.equal(text([after]), 'Z')
})

test('the note that actually crosses the dynamic boundary owns each paginated continuation decoration', () => {
  const value = fixture('endnote', { note: 'B' })
  value.blocks.splice(1, 0, paragraph('reference-second', 'R'))
  const point = { blockId: 'reference-second', offset: 1 }
  insertDocumentNote(value, { anchor: point, focus: point }, 'endnote', { noteId: 'second', showBodyReference: false,
    content: story([paragraph('second-subject', 'D'.repeat(160))]) })
  const before = structuredClone(value), { result } = endnotes(value)
  assertComplete(value.endnotes.note.content.blocks, notes(result)); assertComplete(value.endnotes.second.content.blocks, notes(result, 'second'))
  const continuation = result.noteDecorations.filter(content => content.kind === 'continuationSeparator')
  assert.ok(continuation.length > 0); assert.ok(continuation.every(content => content.sourceNoteId === 'second'))
  assert.deepEqual(value, before)
})


test('the first endnote separator moves with the actual widow opening, not just a nominal first line', () => {
  const value = fixture('endnote', { note: 'B'.repeat(60), continuation: 'C' }), before = structuredClone(value)
  // 100 high minus 40 body and 20 reserved notice leaves exactly a separator
  // and one line. This paragraph requires two lines on the first fragment.
  const { flow, result } = endnotes(value, { used: 40 })
  const first = invocations(result, 'separator').flat()
  assert.equal(first.length, 1)
  assert.equal(first[0].page, 1)
  assert.equal(notes(result)[0].page, 1)
  assert.ok(allLines(notes(result)).filter(line => line.page === 1).length >= 2)
  assertComplete(value.endnotes.note.content.blocks, notes(result))
  assertVisible([...notes(result), ...first], flow.pages)
  assert.deepEqual(value, before)
})

test('an existing top-bottom obstacle never leaves the opening separator alone on the body page', () => {
  const value = fixture('endnote', { note: 'B', continuation: 'C' })
  const plain = endnotes(value)
  assert.equal(notes(plain.result)[0].page, 0)
  const { result } = endnotes(value, { setup: flow => {
    const content = flow.page.content
    flow.addImageObstacle({ x: content.x, y: content.y + 40, width: content.width, height: 45,
      wrappingStyle: 'wrapTopAndBottom', wrapSide: 'both' }, 'body-picture')
  } })
  assert.deepEqual(invocations(result, 'separator').flat().map(item => item.page), [1])
  assert.equal(notes(result)[0].page, 1)
  assert.equal(invocations(result, 'continuationSeparator').length, 0)
  assertComplete(value.endnotes.note.content.blocks, notes(result))
})
