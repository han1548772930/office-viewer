import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, createRun, createTable, runText } from '../src/features/document/model/document-model.ts'
import { DocumentSectionFlow } from '../src/features/document/layout/document-section-flow.ts'
import { appendDocumentBlocks, appendDocumentBlockSteps } from '../src/features/document/layout/document-block-layout.ts'
import { createDocumentFlowResult, documentLayoutReferencePages } from '../src/features/document/layout/document-note-layout-common.ts'
import { documentBlockTransactionSegments } from '../src/features/document/layout/document-block-transaction.ts'
import { DocumentNoteConvergenceBudget } from '../src/features/document/layout/document-note-convergence.ts'
import { resolveDocumentNoteLabels } from '../src/features/document/notes/document-note-numbering.ts'
import { projectDocumentStoryBlocks } from '../src/features/document/model/document-story-blocks.ts'
import { layoutDocument } from '../src/features/document/layout/document-layout.ts'

// Unrun drafts: no runtime, Office roundtrip or performance acceptance claimed.
const measurer = { measure: text => [...text].length * 10 }
const paragraph = (id, text = id, patch = {}) => {
  const block = { ...createParagraph(text), id }
  Object.assign(block.style, { spaceBefore: 0, spaceAfter: 0, lineHeight: 20, spacingRule: 'exact', wordWrap: true,
    widowControl: true, keepLines: false, keepNext: false, pageBreakBefore: false, ...patch })
  return block
}
function tableBlock(id, text) {
  const table = createTable(2, 1)
  for (const [row, value] of table.rows.entries()) value.cells[0].blocks = [paragraph(`${id}-${row}`, text)]
  return { ...paragraph(id, ''), type: 'table', runs: [], metadata: { table } }
}
function model(blocks = []) {
  const value = createBlankDocument(); value.blocks = blocks
  value.metadata.documentCompatibility = { version: 1, mode: 15 }
  value.page = { width: 120, height: 140, marginLeft: 20, marginRight: 20, marginTop: 20, marginBottom: 20 }
  return value
}
function setup(blocks, known = false) {
  const value = model(blocks), base = new DocumentSectionFlow(value).page, committed = []
  const frame = local => ({ ...base, index: local, y: base.y + 200 * local, width: local ? 240 : 120,
    content: { ...base.content, y: base.content.y + 200 * local, width: local ? 200 : 80 }, pageNumber: local + 1,
    sectionPageIndex: local, columnCount: 1, columnGap: 0 })
  const options = { pageFrame: local => { assert.equal(local, committed.length); committed.push(local); return frame(local) },
    ...(known ? { previewPageFrame: frame } : {}) }, flow = new DocumentSectionFlow(value, options)
  return { value, flow, result: createDocumentFlowResult(flow), options, committed }
}
const append = (state, blocks = state.value.blocks, options = {}) => appendDocumentBlocks(blocks, state.flow, state.result, measurer,
  { balanceColumns: false, ...options })
const section = id => ({ ...paragraph(id, ''), type: 'sectionBreak', runs: [], sectionBreak: { type: 'nextPage' } })
const signature = state => ({ lines: state.result.lines, cells: state.result.cells, tables: state.result.tableFragments,
  containers: state.result.containers, structures: state.result.structureFragments, dividers: state.result.dividers })

test('safe replay segments join independent paragraphs, keep chains and tables without crossing explicit boundaries', () => {
  const blocks = [paragraph('a'), paragraph('b', 'B', { keepNext: true }), tableBlock('table', 'T'),
    { ...paragraph('page', ''), type: 'pageBreak' }, paragraph('c'), paragraph('d', 'D', { pageBreakBefore: true }), section('section'), paragraph('e')]
  assert.deepEqual([...documentBlockTransactionSegments(blocks, new DocumentSectionFlow(model(blocks)))], [
    { start: 0, end: 3, replayable: true }, { start: 3, end: 4, replayable: false },
    { start: 4, end: 6, replayable: true }, { start: 6, end: 7, replayable: false }, { start: 7, end: 8, replayable: true },
  ])
})

test('late destination discovery replays earlier independent source groups and commits each provider frame once', () => {
  const blocks = [paragraph('early', 'E'), paragraph('middle', 'M'), tableBlock('late', 'A😀B'.repeat(20))], state = setup(blocks), known = setup(blocks, true)
  let firstEarly
  for (const progress of appendDocumentBlockSteps(blocks, state.flow, state.result, measurer, { balanceColumns: false })) {
    if (progress.completed === 1 && firstEarly === undefined) firstEarly = state.result.lines.find(line => line.target.blockId === 'early')
  }
  append(known)
  assert.ok(firstEarly); assert.notEqual(state.result.lines.find(line => line.target.blockId === 'early'), firstEarly)
  assert.deepEqual(signature(state), signature(known))
  assert.deepEqual(state.committed, Array.from({ length: state.committed.length }, (_, index) => index))
})

test('a later independent table failure restores the entire current segment and preserves previously published objects', () => {
  const state = setup([]); append(state, [paragraph('published', 'P')])
  const prefix = state.result.lines[0], pages = structuredClone(state.flow.pages), cursor = state.flow.cursor,
    fault = new Error('late provider failed'), source = [paragraph('new-first', 'F'), paragraph('new-second', 'S'), tableBlock('late', 'T'.repeat(160))]
  state.options.pageFrame = () => { throw fault }
  assert.throws(() => append(state, source), error => error === fault)
  assert.deepEqual(state.flow.pages, pages); assert.equal(state.flow.cursor, cursor)
  assert.deepEqual(state.result.lines, [prefix]); assert.equal(state.result.lines[0], prefix)
  assert.equal(state.result.cells.length, 0); assert.equal(state.result.tableFragments, undefined)
})

test('nested structure failure retracts earlier independent groups and all child geometry', () => {
  const nested = { ...paragraph('quote', ''), type: 'quote', children: [paragraph('child', 'C'), tableBlock('inner', 'T'.repeat(200))] },
    state = setup([paragraph('outside', 'O'), nested]), pages = structuredClone(state.flow.pages), fault = new Error('nested destination failed')
  state.options.pageFrame = () => { throw fault }
  assert.throws(() => append(state), error => error === fault)
  assert.equal(state.result.lines.length, 0); assert.equal(state.result.cells.length, 0)
  assert.equal(state.result.containers, undefined); assert.equal(state.result.structureFragments, undefined)
  assert.deepEqual(state.flow.pages, pages)
})

test('section callbacks remain outside segment replay while later groups still recover destination geometry', () => {
  const state = setup([paragraph('before', 'B'), section('section'), paragraph('after', 'A'), tableBlock('table', 'T'.repeat(100))])
  let calls = 0; append(state, undefined, { beforeSectionBreak: () => { calls++ } })
  assert.equal(calls, 1); assert.equal(state.result.lines.filter(line => line.target.blockId === 'before').length, 1)
  assert.equal(state.result.sourceBreaks.filter(item => item.blockId === 'section').length, 2)
})

test('a nested section boundary excludes its enclosing group while adjacent safe groups stay separate', () => {
  const nested = { ...paragraph('quote', ''), type: 'quote', children: [section('nested-section'), paragraph('child')] },
    blocks = [paragraph('before'), nested, paragraph('after')]
  assert.deepEqual([...documentBlockTransactionSegments(blocks, new DocumentSectionFlow(model(blocks)))], [
    { start: 0, end: 1, replayable: true }, { start: 1, end: 2, replayable: false }, { start: 2, end: 3, replayable: true },
  ])
})

test('segment replay retains paragraph continuation offsets and the final decorated inset', () => {
  const source = [paragraph('first', 'F'.repeat(80)), paragraph('last', 'L'.repeat(100))], state = setup(source), known = setup(source, true)
  const options = { continuation: { offset: 24, lineIndex: 3 }, endInset: 13 }
  append(state, source, options); append(known, source, options)
  assert.deepEqual(signature(state), signature(known)); assert.equal(state.flow.cursor, known.flow.cursor)
  const first = state.result.lines.filter(line => line.target.blockId === 'first')
  assert.equal(first[0].start, 24); assert.equal(first.at(-1).end, 80)
  assert.equal(first.flatMap(line => line.glyphs).map(glyph => glyph.text).join(''), 'F'.repeat(56))
})

const story = blocks => projectDocumentStoryBlocks({ blocks, runs: [], paragraphs: [] }, 'display').content
function noteChain(count) {
  const value = model([paragraph('body', 'B')]); value.footnotes = {}
  let owner = value.blocks[0]
  // Imported legacy source can contain nested note references. The editor's
  // public insertion command still correctly restricts new references to body.
  for (let index = 0; index < count; index++) {
    const id = `note-${index}`, run = createRun('1', { metadata: { note: { type: 'footnote', noteId: id } } })
    owner.runs.push(run)
    const content = story([paragraph(`content-${index}`, `N${index}`)])
    value.footnotes[id] = { id, text: `N${index}`, content, referenceBlockId: owner.id, referenceRunId: run.id }
    owner = content.blocks[0]
  }
  return value
}
const state = (references, reservations = []) => ({ references: new Map(references), reservations: new Map(reservations),
  footnoteNotices: new Set(), endnoteNotices: new Set(), separators: new Map() })
const pages = count => Array.from({ length: count }, (_, index) => [`footnote:note-${index}`, index])

test('more than 64 nonrepeating dependency waves earn bounded source progress without changing the model', () => {
  const value = noteChain(80), before = structuredClone(value), labels = resolveDocumentNoteLabels(value), budget = new DocumentNoteConvergenceBudget(labels)
  for (let count = 1; count <= 80; count++) assert.equal(budget.completePass(state(pages(count), [[0, count]]), labels), true)
  assert.equal(budget.passes, 80); assert.ok(budget.allowedPasses > 80); assert.equal(budget.maximumPasses, 224)
  assert.deepEqual(value, before)
})

test('unchanged descendant capacity earns stability only after its reachable owner is stable in the same pass', () => {
  const labels = resolveDocumentNoteLabels(noteChain(2)), budget = new DocumentNoteConvergenceBudget(labels)
  budget.completePass(state(pages(2), [[0, 20], [1, 20]]), labels)
  budget.completePass(state(pages(2), [[0, 30], [1, 20]]), labels)
  assert.equal(budget.allowedPasses, 66)
  budget.completePass(state(pages(2), [[0, 30], [1, 20]]), labels)
  assert.equal(budget.allowedPasses, 68)
})

test('continuous page drift and changing capacity cannot grant unbounded convergence passes', () => {
  const labels = resolveDocumentNoteLabels(noteChain(1)), budget = new DocumentNoteConvergenceBudget(labels)
  let allowed = true
  while (allowed) allowed = budget.completePass(state([['footnote:note-0', budget.passes]], [[budget.passes, budget.passes + 1]]), labels)
  assert.equal(budget.passes, 65); assert.equal(budget.allowedPasses, 65)
  assert.equal(budget.stopReason, 'no-new-dependency-progress')
})

test('a formerly stable state cannot earn fresh credits after oscillation or a missing reference', () => {
  const labels = resolveDocumentNoteLabels(noteChain(1)), budget = new DocumentNoteConvergenceBudget(labels), first = state(pages(1), [[0, 20]])
  budget.completePass(first, labels); budget.completePass(first, labels)
  assert.equal(budget.allowedPasses, 66)
  for (let index = 0; index < 10; index++) {
    budget.completePass(state([]), labels); budget.completePass(first, labels); budget.completePass(first, labels)
  }
  assert.equal(budget.allowedPasses, 66)
})

test('unreachable or cyclic note ownership never grants arrivals or invents a body root', () => {
  const source = resolveDocumentNoteLabels(noteChain(2)), labels = new Map(source)
  labels.set('footnote:note-0', { ...source.get('footnote:note-0'), reference: { ...source.get('footnote:note-0').reference,
    host: { kind: 'note', noteKind: 'footnote', noteId: 'note-1' } } })
  const cycle = new DocumentNoteConvergenceBudget(labels)
  assert.equal(cycle.maximumPasses, 64); cycle.completePass(state(pages(2)), labels); assert.equal(cycle.allowedPasses, 64)
  labels.set('footnote:note-0', { ...source.get('footnote:note-0'), reference: { ...source.get('footnote:note-0').reference,
    host: { kind: 'note', noteKind: 'footnote', noteId: 'missing' } } })
  const orphan = new DocumentNoteConvergenceBudget(labels)
  orphan.completePass(state(pages(2)), labels); assert.equal(orphan.allowedPasses, 64)
})

test('story roots need actual visible references and linked inactive ownership receives no credits', () => {
  const source = resolveDocumentNoteLabels(noteChain(1)), label = source.get('footnote:note-0'), labels = new Map([
    ['footnote:note-0', { ...label, reference: { ...label.reference, host: { kind: 'story', sectionId: 'first', story: 'headerDefault' } } }],
  ]), budget = new DocumentNoteConvergenceBudget(labels)
  budget.completePass(state([]), labels); assert.equal(budget.allowedPasses, 64)
  budget.completePass(state(pages(1)), labels); assert.equal(budget.allowedPasses, 65)
  labels.get('footnote:note-0').reference.linked = true
  const inactive = new DocumentNoteConvergenceBudget(labels); inactive.completePass(state(pages(1)), labels)
  assert.equal(inactive.allowedPasses, 64)
})

test('invalid or out-of-budget physical references never extend the convergence task', () => {
  const labels = resolveDocumentNoteLabels(noteChain(1)), budget = new DocumentNoteConvergenceBudget(labels)
  for (const page of [-1, 0.5, NaN, Infinity, 40_000]) budget.completePass(state([['footnote:note-0', page]]), labels)
  assert.equal(budget.allowedPasses, 64)
})

test('numbering, separator and notice changes postpone the single stability credit', () => {
  const labels = resolveDocumentNoteLabels(noteChain(1)), budget = new DocumentNoteConvergenceBudget(labels), current = state(pages(1), [[0, 20]])
  budget.completePass(current, labels)
  current.footnoteNotices.add(0); budget.completePass(current, labels)
  current.endnoteNotices.add(0); budget.completePass(current, labels)
  current.separators.set(0, 'continuationSeparator'); budget.completePass(current, labels)
  const numbered = new Map([...labels].map(([key, label]) => [key, { ...label, label: 'II', number: 2 }]))
  budget.completePass(current, numbered); assert.equal(budget.allowedPasses, 65)
  budget.completePass(current, numbered); assert.equal(budget.allowedPasses, 66)
})

test('many independent proven arrivals and stable capacities still obey the absolute task-pass limit', () => {
  const original = resolveDocumentNoteLabels(noteChain(1)).get('footnote:note-0'), labels = new Map()
  for (let index = 0; index < 3000; index++) labels.set(`footnote:root-${index}`, { ...original, reference: { ...original.reference,
    note: { ...original.reference.note, id: `root-${index}` }, run: { ...original.reference.run, id: `root-run-${index}` } } })
  const budget = new DocumentNoteConvergenceBudget(labels), current = state([...labels.keys()].map(key => [key, 0]), [[0, 20]])
  budget.completePass(current, labels); budget.completePass(current, labels)
  assert.equal(budget.maximumPasses, 4096); assert.equal(budget.allowedPasses, 4096)
})

test('an imported 72-note dependency chain reaches every real note region through the production paginator', () => {
  const value = noteChain(72)
  value.page.height = 6000 // Isolate dependency propagation from page-capacity pressure.
  const before = structuredClone(value), output = layoutDocument(value, measurer), actual = documentLayoutReferencePages(output)
  assert.equal(actual.size, 72)
  assert.equal(output.diagnostics?.some(item => item.code === 'DOCUMENT_NOTE_LAYOUT_NOT_CONVERGED') ?? false, false)
  for (const note of Object.values(value.footnotes)) {
    assert.ok(actual.has(`footnote:${note.id}`))
    const blocks = note.content.blocks, content = output.auxiliaryContent.filter(item => item.host.kind === 'note' && item.host.noteId === note.id),
      lines = content.flatMap(item => item.lines).filter(line => line.target.blockId === blocks[0].id)
    assert.ok(lines.length > 0); assert.equal(Math.max(...lines.map(line => line.end)), runText(blocks[0].runs).length)
  }
  assert.deepEqual(value, before)
})
