import assert from 'node:assert/strict'
import { test, vi } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { bindDocumentComparisonStorageProvider, hasDocumentComparisonStorageProvider, registerDocumentComparisonCommands,
  DOCUMENT_COMPARISON_COMMANDS, withDocumentComparisonFile, withDocumentComparisonSource } from '../src/api/document-comparison-commands.ts'
import { documentFromPublicInput } from '../src/api/document-input.ts'
import { documentToPublicSnapshot } from '../src/api/document-output.ts'
import { assertDocumentSnapshotViewPermission } from '../src/api/document-snapshot-permissions.ts'
import { permissionTargetsForChangedParagraphRevisions } from '../src/features/document/permissions/document-permissions.ts'
import { createParagraph, createRun, createTable, runText, tableForBlock } from '../src/features/document/model/document-model.ts'
import { documentRevisionState, reconcileDocumentRevisionsAfterEdit, setDocumentRevisionState } from '../src/features/document/model/document-revisions.ts'
import { createDocumentRevisionPreview, readDocumentReview, resolveDocumentRevisions } from '../src/features/document/services/document-review.ts'
import { applyDocumentComparison } from '../src/features/document/services/document-review-comparison.ts'

// Drafts; Office WASM and browser acceptance are deferred.
const context = { documentId: 'original', userId: 'current-user' }
const date = '2026-12-05T00:00:00Z'
function document(id, ...lines) {
  return { ...createBlankDocument(), id, name: id, blocks: lines.map((text, index) => ({ ...createParagraph(text), id: `${id}-${index}` })) }
}
const text = model => model.blocks.map(block => runText(block.runs)).join('\n')
const review = model => readDocumentReview(model, context, true).items.map(item => [item.kind, item.author, item.text])
function markAddition(model, id, author, content) {
  const startOffset = text(model).indexOf(content)
  const change = { id, blockId: model.blocks[0].id, kind: 'insertion', startOffset,
    endOffset: startOffset + content.length, date, author }
  setDocumentRevisionState(model, { version: 1, tracking: true, changes: [change], unresolved: [] })
}

test('word comparison transfers changed formatting and leaves stable original and final revisions', () => {
  const original = document('original', 'Characters 🙂 kept'), revised = document('revised', 'Character 🙂 kept')
  original.blocks[0].runs = [createRun('Characters', { bold: true }), createRun(' 🙂 kept')]
  revised.blocks[0].runs = [createRun('Character', { italic: true }), createRun(' 🙂 kept')]
  const before = cloneModel(original)
  const sourceSnapshot = cloneModel(revised)
  const result = applyDocumentComparison(original, revised, 'compare', { reviewer: 'Reviser' }, context, date)
  reconcileDocumentRevisionsAfterEdit(before, original, { userId: context.userId, trackingOverride: true })
  assert.deepEqual(result, { changed: true, insertions: 1, deletions: 1, acceptedExisting: 0 })
  assert.deepEqual(review(original), [['deletion', 'Reviser', 'Characters'], ['insertion', 'Reviser', 'Character']])
  assert.equal(text(createDocumentRevisionPreview(original, 'original')), 'Characters 🙂 kept')
  assert.equal(text(createDocumentRevisionPreview(original, 'final')), 'Character 🙂 kept')
  const accepted = cloneModel(original)
  resolveDocumentRevisions(accepted, 'accept', { all: true }, context)
  assert.deepEqual(review(accepted), [])
  assert.equal(accepted.blocks[0].runs.find(run => run.text === 'Character').italic, true)
  resolveDocumentRevisions(original, 'reject', { all: true }, context)
  assert.equal(text(original), 'Characters 🙂 kept')
  assert.equal(original.blocks[0].runs.find(run => run.text === 'Characters').bold, true)
  assert.deepEqual(revised, sourceSnapshot)
})

test('comparison confirms destination acceptance and compares both final texts by grapheme', () => {
  const original = document('original', 'a👩‍💻b'), revised = document('revised', 'a👩‍🔬b')
  markAddition(original, 'old-review', 'Mira', '👩‍💻'); markAddition(revised, 'incoming-review', 'Rae', '👩‍🔬')
  const previous = cloneModel(original)
  assert.throws(() => applyDocumentComparison(original, revised, 'compare', {}, context, date), /确认接受/)
  assert.deepEqual(original, previous)
  const result = applyDocumentComparison(original, revised, 'compare', { acceptExistingChanges: true, granularity: 'character' }, context, date)
  assert.equal(result.acceptedExisting, 1)
  assert.deepEqual(review(original), [['deletion', context.userId, '👩‍💻'], ['insertion', context.userId, '👩‍🔬']])
  assert.equal(text(createDocumentRevisionPreview(original, 'original')), 'a👩‍💻b')
  assert.equal(documentRevisionState(original).tracking, true)
})

test('paragraph tabs and soft breaks compare as real editable revision ranges', () => {
  const original = document('original', 'A\n🙂B'), revised = document('revised', 'A\t🙂B')
  assert.equal(applyDocumentComparison(original, document('equivalent', 'A\u2028🙂B'), 'compare', {}, context, date).changed, false)
  assert.deepEqual(applyDocumentComparison(original, revised, 'compare', { granularity: 'character' }, context, date),
    { changed: true, insertions: 1, deletions: 1, acceptedExisting: 0 })
  const { changes } = documentRevisionState(original)
  assert.deepEqual(changes.map(change => [change.kind, change.startOffset, change.endOffset]), [['deletion', 1, 1], ['insertion', 1, 2]])
  assert.equal(text(createDocumentRevisionPreview(original, 'original')), 'A\u2028🙂B')
  const accepted = cloneModel(original)
  resolveDocumentRevisions(accepted, 'accept', { all: true }, context)
  assert.equal(text(accepted), 'A\t🙂B')
  resolveDocumentRevisions(original, 'reject', { all: true }, context)
  assert.equal(text(original), 'A\u2028🙂B')
  assert.equal(original.blocks.length, 1)
  const positioned = document('positioned', 'A\n🙂B')
  positioned.blocks[0].metadata.nativeComplexInlineBreak = true
  assert.throws(() => applyDocumentComparison(positioned, revised, 'compare', {}, context, date), /非行内正文/)
})

test('combine rebases both authors and compares independently modified untracked text', () => {
  const original = document('original', 'red warm amber green blue'), revised = document('revised', 'red amber deep green cyan')
  // Word relationship IDs can collide across documents. The destination keeps its identity.
  markAddition(original, 'same-native-id', 'Mira', 'warm '); markAddition(revised, 'same-native-id', 'Rae', 'deep ')
  const result = applyDocumentComparison(original, revised, 'combine', { reviewer: 'Comparer' }, context, date)
  assert.deepEqual(result, { changed: true, insertions: 3, deletions: 1, acceptedExisting: 0 })
  assert.equal(text(original), 'red warm amber deep green cyan')
  assert.deepEqual(review(original), [['insertion', 'Mira', 'warm '], ['insertion', 'Rae', 'deep '], ['deletion', 'Comparer', 'blue'], ['insertion', 'Comparer', 'cyan']])
  const tracked = documentRevisionState(original).changes
  assert.equal(tracked[0].id, 'same-native-id')
  assert.equal(new Set(tracked.map(change => change.id)).size, 4)
  assert.ok(tracked.every(change => change.blockId === 'original-0' && change.date === date))
  assert.equal(text(createDocumentRevisionPreview(original, 'original')), 'red amber green blue')
  const selected = tracked[1]
  resolveDocumentRevisions(original, 'reject', { id: selected.id }, context)
  assert.equal(text(original), 'red warm amber green cyan')
  resolveDocumentRevisions(original, 'accept', { all: true }, context)
  assert.deepEqual(review(original), [])
})

test('conflicting branch additions, structural changes and scoped denial are atomic', () => {
  const original = document('original', 'one left two'), revised = document('revised', 'one right two')
  markAddition(original, 'left-id', 'Mira', 'left '); markAddition(revised, 'right-id', 'Rae', 'right ')
  const previous = cloneModel(original)
  assert.throws(() => applyDocumentComparison(original, revised, 'combine', {}, context, date), /重叠/)
  assert.deepEqual(original, previous)
  assert.throws(() => applyDocumentComparison(original, document('other', 'New', 'Paragraph'), 'compare', { acceptExistingChanges: true }, context, date), /末尾/)
  assert.deepEqual(original, previous)
  const locked = document('original', 'unchanged first', 'Secret word')
  locked.permissionRules = [{ id: 'denied', scope: 'paragraph', targetId: 'original-1', action: 'edit', effect: 'deny', userIds: [context.userId] }]
  const snapshot = cloneModel(locked)
  assert.throws(() => applyDocumentComparison(locked, document('other', 'new first', 'New word'), 'compare', {}, context, date), /permission denied/)
  assert.deepEqual(locked, snapshot)
})

function tableDocument(id, first, second) {
  const model = document(id, 'Cover'), table = createTable(1, 2)
  const cells = table.rows[0].cells
  cells[0].blocks = [{ ...createParagraph(first), id: `${id}-left` }]
  cells[1].blocks = [{ ...createParagraph(second), id: `${id}-right` }]
  model.blocks.push({ ...createParagraph(), id: `${id}-table`, type: 'table', runs: [], metadata: { table, html: '<table>cached</table>' } })
  return { model, table, cells }
}

function cellTexts(model) { return tableForBlock(model.blocks[1]).rows[0].cells.map(cell => runText(cell.blocks[0].runs)) }

test('compare only matching cell paragraphs and reject denied, structural or style changes without a partial apply', () => {
  const original = tableDocument('original', 'First draft', 'Second draft')
  const revised = tableDocument('changed', 'First final', 'Second final')
  const ids = original.cells.map(cell => [cell.id, cell.blocks[0].id])
  original.model.permissionRules = [{ id: 'guard', scope: 'paragraph', targetId: 'original-right', action: 'edit', effect: 'deny', userIds: [context.userId] }]
  const before = cloneModel(original.model)
  assert.throws(() => applyDocumentComparison(original.model, revised.model, 'compare', {}, context, date), /permission denied/i)
  assert.deepEqual(original.model, before)
  original.model.permissionRules = []
  revised.cells[1].style.fill = '#fc0'
  assert.throws(() => applyDocumentComparison(original.model, revised.model, 'compare', {}, context, date), /表格结构或格式不同/)
  delete revised.cells[1].style.fill
  revised.cells[1].blocks.push(createParagraph('Extra paragraph'))
  assert.throws(() => applyDocumentComparison(original.model, revised.model, 'compare', {}, context, date), /段落数量不同/)
  revised.cells[1].blocks.pop()
  revised.table.columnWidths = [120, 100]
  assert.throws(() => applyDocumentComparison(original.model, revised.model, 'compare', {}, context, date), /表格结构或格式不同/)
  revised.table.columnWidths = []
  revised.table.style = { ...revised.table.style, layout: 'auto' }
  assert.throws(() => applyDocumentComparison(original.model, revised.model, 'compare', {}, context, date), /表格结构或格式不同/)
  delete revised.table.style.layout

  const represent = model => documentFromPublicInput(documentToPublicSnapshot(model), { ...createBlankDocument(), id: model.id })
  for (const model of [represent(original.model), original.model]) {
    assert.deepEqual(applyDocumentComparison(model, revised.model, 'compare', {}, context, date),
      { changed: true, insertions: 2, deletions: 2, acceptedExisting: 0 })
    assert.deepEqual(cellTexts(model), ['First final', 'Second final'])
    assert.deepEqual(tableForBlock(model.blocks[1]).rows[0].cells.map(cell => [cell.id, cell.blocks[0].id]), ids)
    assert.equal(model.blocks[1].metadata.html, undefined)
    const items = readDocumentReview(model, context, true).items
    assert.deepEqual(items.map(item => [item.selection.anchor.blockId, item.selection.anchor.col, item.selection.anchor.cellBlockId]),
      [['original-table', 0, 'original-left'], ['original-table', 0, 'original-left'], ['original-table', 1, 'original-right'], ['original-table', 1, 'original-right']])
    assert.deepEqual(cellTexts(createDocumentRevisionPreview(model, 'original')), ['First draft', 'Second draft'])
    resolveDocumentRevisions(model, 'reject', { all: true }, context)
    assert.deepEqual(cellTexts(model), ['First draft', 'Second draft'])
  }
})

test('table comparison preserves implicit fixed layout and explicit auto layout through public import', () => {
  for (const [originalLayout, revisedLayout] of [[undefined, 'fixed'], ['fixed', undefined], ['auto', 'auto']]) {
    const original = tableDocument('original', 'Left same', 'Right old')
    const revised = tableDocument('revised', 'Left same', 'Right new')
    original.table.style = { ...original.table.style, ...(originalLayout ? { layout: originalLayout } : {}) }
    revised.table.style = { ...revised.table.style, ...(revisedLayout ? { layout: revisedLayout } : {}) }
    const represented = documentFromPublicInput(documentToPublicSnapshot(original.model), { ...createBlankDocument(), id: original.model.id })
    assert.deepEqual(applyDocumentComparison(represented, revised.model, 'compare', {}, context, date),
      { changed: true, insertions: 1, deletions: 1, acceptedExisting: 0 })
    assert.deepEqual(cellTexts(represented), ['Left same', 'Right new'])
    resolveDocumentRevisions(represented, 'reject', { all: true }, context)
    assert.deepEqual(cellTexts(represented), ['Left same', 'Right old'])
    assert.equal(tableForBlock(represented.blocks[1]).style.layout, originalLayout ?? 'fixed')
  }
})

test('a cell revision matches the logical column and opens the destination stored cell', () => {
  const original = tableDocument('original', 'Left same', 'Right old')
  const revised = tableDocument('revised', 'Left same', 'Right new')
  original.cells.reverse()
  const ids = original.cells.map(cell => cell.id)
  assert.deepEqual(applyDocumentComparison(original.model, revised.model, 'compare', {}, context, date),
    { changed: true, insertions: 1, deletions: 1, acceptedExisting: 0 })
  assert.deepEqual(cellTexts(original.model), ['Right new', 'Left same'])
  assert.deepEqual(original.cells.map(cell => cell.id), ids)
  assert.deepEqual(readDocumentReview(original.model, context, true).items.map(({ selection }) =>
    [selection.anchor.col, selection.anchor.cellBlockId]), [[0, 'original-right'], [0, 'original-right']])
  resolveDocumentRevisions(original.model, 'reject', { all: true }, context)
  assert.deepEqual(cellTexts(original.model), ['Right old', 'Left same'])
})

test('combining matching tables preserves both authors and supports a cell-only decision', () => {
  const original = tableDocument('original', 'One Alice', 'Two'), revised = tableDocument('revised', 'One', 'Two Rae')
  for (const [model, id, author] of [[original.model, 'original-left', 'Alice'], [revised.model, 'revised-right', 'Rae']]) {
    setDocumentRevisionState(model, { version: 1, tracking: false, unresolved: [], changes: [{ id: 'duplicate-source-id',
      kind: 'insertion', blockId: id, author, date, startOffset: 3, endOffset: 4 + author.length }] })
  }
  assert.deepEqual(applyDocumentComparison(original.model, revised.model, 'combine', {}, context, date),
    { changed: true, insertions: 2, deletions: 0, acceptedExisting: 0 })
  assert.deepEqual(cellTexts(original.model), ['One Alice', 'Two Rae'])
  const [left, right] = readDocumentReview(original.model, context, true).items
  assert.deepEqual([left, right].map(item => [item.author, item.selection.anchor.col]), [['Alice', 0], ['Rae', 1]])
  resolveDocumentRevisions(original.model, 'reject', { id: left.id }, context)
  resolveDocumentRevisions(original.model, 'accept', { id: right.id }, context)
  assert.deepEqual(cellTexts(original.model), ['One', 'Two Rae'])
})

test('parser and Facade representations can compare without treating stream provenance as edits', () => {
  const raw = document('original', 'Before now'), incoming = document('incoming', 'After now')
  for (const model of [raw, incoming]) {
    const block = model.blocks[0]
    block.style.lineHeight = 17
    block.style.spacingRule = 'exact'
    block.style.align = 'center'
    block.metadata.source = { id: block.id, details: { sourceFormat: { version: 1, propertiesXml: '<w:pPr/>' } } }
    block.runs[0].metadata = { source: { text: text(model), sourceFormat: { version: 1, propertiesXml: '<w:rPr/>' } } }
    delete block.runs[0].eastAsiaFontFamily
  }
  const represent = model => documentFromPublicInput(documentToPublicSnapshot(model), { ...createBlankDocument(), id: model.id, name: model.name })
  for (const destination of [cloneModel(raw), represent(raw)]) {
    const result = applyDocumentComparison(destination, incoming, 'compare', {}, context, date)
    assert.deepEqual(result, { changed: true, insertions: 1, deletions: 1, acceptedExisting: 0 })
    assert.equal(text(destination), 'After now')
    assert.equal(text(createDocumentRevisionPreview(destination, 'original')), 'Before now')
    assert.equal(destination.blocks[0].style.align, 'center')
  }
  const anchor = represent(raw), custom = represent(raw)
  anchor.metadata.univerBodySource.body.customDecorations = [{ startIndex: 0, endIndex: 1 }]
  custom.blocks[0].metadata.univerBodyParagraphSource.paragraph.paragraphStyle.tabStops = [{ offset: 20 }]
  const nativeChanged = cloneModel(incoming)
  nativeChanged.blocks[0].metadata.source.details.sourceFormat.propertiesXml = '<w:pPr><w:bidi/></w:pPr>'
  assert.throws(() => applyDocumentComparison(anchor, incoming, 'compare', {}, context, date), /非行内正文/)
  assert.throws(() => applyDocumentComparison(custom, incoming, 'compare', {}, context, date), /段落格式不同/)
  assert.throws(() => applyDocumentComparison(raw, nativeChanged, 'compare', {}, context, date), /段落格式不同/)
  assert.equal(text(raw), 'Before now')
})

function registerComparisonFixture(parserFactory) {
  const base = document('original', 'Before'), incoming = document('incoming', 'After')
  const registered = new Map(), history = { units: { original: {} }, captureSavepoint: () => ({ generation: 1, revision: 0 }) }
  const fixture = { base, incoming, revision: 3, commits: 0 }
  const api = {
    get authority() { return this },
    currentUserId: context.userId, getDocumentModel: () => base, getDocumentRevision: () => fixture.revision, activeDocumentId: base.id,
    editor: { state: { activeKind: 'document' }, history }, documentInput: { get: () => undefined }, events: { addEvent: () => ({ dispose() {} }) },
    assertContentReadAllowed() {}, assertContentEditAllowed() {},
    registerCommand(id, run) { registered.set(id, run); return { dispose() {} } },
    commitDocument(_id, _label, update) { fixture.commits++; update(base); return true },
  }
  registerDocumentComparisonCommands(api, parserFactory)
  return Object.assign(fixture, { api, compare: registered.get(DOCUMENT_COMPARISON_COMMANDS.compare) })
}

const fakeDocx = { name: 'incoming.docx', size: 1, arrayBuffer: async () => new Uint8Array([1]).buffer }

test('a stale parser completion never enters the document write transaction', async () => {
  let complete, released = false
  const fixture = registerComparisonFixture(() => ({ parse: () => new Promise(resolve => { complete = resolve }), dispose: () => { released = true } }))
  const pending = fixture.compare(withDocumentComparisonFile({ unitId: fixture.base.id, expectedRevision: fixture.revision }, fakeDocx))
  fixture.revision++
  complete({ kind: 'document', format: 'docx', model: fixture.incoming })
  await assert.rejects(pending, /会话已改变/)
  assert.equal(fixture.commits, 0); assert.equal(released, true)
})

test('a hosted source is scoped to the instance and cannot complete for a replaced picker', async () => {
  let parsed = 0, resolveOld, started, oldSignal
  const began = new Promise(resolve => { started = resolve })
  const fixture = registerComparisonFixture(() => ({ parse: async file => {
    assert.equal(file, fakeDocx); parsed++
    return { kind: 'document', format: 'docx', model: fixture.incoming }
  }, dispose() {} }))
  const other = registerComparisonFixture(() => { throw new Error('another instance must never start the parser') })
  const first = bindDocumentComparisonStorageProvider(fixture.api, ({ unitId, userId, mode, signal }) => {
    oldSignal = signal
    assert.deepEqual([unitId, userId, mode], [fixture.base.id, context.userId, 'compare'])
    return new Promise(resolve => { resolveOld = resolve; started() })
  })
  const choose = value => value.compare(withDocumentComparisonSource({ unitId: value.base.id }, { kind: 'storage' }))
  try {
    assert.equal(hasDocumentComparisonStorageProvider(fixture.api), true)
    assert.equal(hasDocumentComparisonStorageProvider(other.api), false)
    await assert.rejects(choose(other), /没有提供/)
    const pending = choose(fixture)
    await began
    const cancellation = bindDocumentComparisonStorageProvider(fixture.api, () => null)
    await assert.rejects(pending, /存储选择器已更改/)
    assert.equal(oldSignal.aborted, true)
    resolveOld(fakeDocx)
    assert.equal(await choose(fixture), false)
    assert.equal(parsed, 0); assert.equal(fixture.commits, 0)
    cancellation.dispose()
    const accepted = bindDocumentComparisonStorageProvider(fixture.api, () => fakeDocx)
    try { assert.equal((await choose(fixture)).changed, true) } finally { accepted.dispose() }
    assert.equal(parsed, 1); assert.equal(fixture.commits, 1); assert.equal(text(fixture.base), 'After')
  } finally { first.dispose() }
  assert.equal(hasDocumentComparisonStorageProvider(fixture.api), false)
})

test('HTTP comparison reuses the parser and enforces the download size before publication', async () => {
  let parsed = 0, cancelled = false
  const fixture = registerComparisonFixture(() => ({ parse: async file => {
    assert.equal(file.name, 'comparison.docx'); assert.equal(file.size, 2); parsed++
    return { kind: 'document', format: 'docx', model: fixture.incoming }
  }, dispose() {} }))
  const load = source => withDocumentComparisonSource({ unitId: fixture.base.id }, source)
  assert.throws(() => load('file:///private/revision.docx'), /HTTP/)
  const fetch = vi.spyOn(globalThis, 'fetch')
  try {
    fetch.mockResolvedValueOnce(new Response(new ReadableStream({ cancel() { cancelled = true } }),
      { headers: { 'Content-Length': String(16 * 1024 * 1024 + 1) } }))
    await assert.rejects(fixture.compare(load('https://files.example.test/revision')), /文件预算/)
    assert.equal(cancelled, true); assert.equal(parsed, 0); assert.equal(fixture.commits, 0)
    fetch.mockResolvedValueOnce(new Response(new Uint8Array([1, 2])))
    const input = load('https://files.example.test/revision#ignored')
    assert.deepEqual(Object.keys(input), ['unitId'])
    const result = await fixture.compare(input)
    assert.equal(result.changed, true); assert.equal(parsed, 1); assert.equal(fixture.commits, 1)
    assert.equal(fetch.mock.lastCall[0].href, 'https://files.example.test/revision')
    assert.equal(fetch.mock.lastCall[1].credentials, 'omit')
  } finally { fetch.mockRestore() }
})


test('whole paragraphs retain topology, formatting and stable positions through out-of-order decisions', () => {
  const original = document('original', 'Retired first', 'Retired second', 'Cover', 'Home', 'End')
  original.blocks[0].style.align = 'center'
  original.blocks[0].runs[0].bold = true
  const revised = document('revised', 'Cover', 'Home', 'Inserted 🙂', '', 'End')
  const previous = cloneModel(original), result = applyDocumentComparison(original, revised, 'compare', { reviewer: 'Mira' }, context, date)
  assert.deepEqual(result, { changed: true, insertions: 2, deletions: 2, acceptedExisting: 0 })
  assert.deepEqual(original.blocks.map(block => runText(block.runs)), ['Cover', 'Home', 'Inserted 🙂', '', 'End'])
  assert.deepEqual(documentRevisionState(original).changes, [], 'no fake inline paragraph changes')
  assert.equal(text(createDocumentRevisionPreview(original, 'original')), text(previous))
  assert.equal(text(createDocumentRevisionPreview(original, 'final')), text(revised))
  assert.deepEqual(createDocumentRevisionPreview(original, 'markup').blocks.map(block => runText(block.runs)),
    ['Retired first', 'Retired second', 'Cover', 'Home', 'Inserted 🙂', '', 'End'])
  const [first, second, added, blank] = readDocumentReview(original, context, true).items
  assert.deepEqual([first, second, added, blank].map(item => [item.kind, item.scope, item.text]), [
    ['deletion', 'paragraph', 'Retired first'], ['deletion', 'paragraph', 'Retired second'],
    ['insertion', 'paragraph', 'Inserted 🙂'], ['insertion', 'paragraph', ''],
  ])
  assert.equal(first.selection.anchor.blockId, 'original-2')
  assert.equal(first.selection.anchor.offset, 0)
  assert.equal(added.selection.focus.offset, 'Inserted 🙂'.length)
  resolveDocumentRevisions(original, 'reject', { id: second.id }, context)
  assert.equal(readDocumentReview(original, context, true).items[0].selection.anchor.blockId, 'original-1')
  resolveDocumentRevisions(original, 'reject', { id: first.id }, context)
  assert.deepEqual(original.blocks[0], previous.blocks[0])
  resolveDocumentRevisions(original, 'reject', { selection: added.selection }, context)
  resolveDocumentRevisions(original, 'accept', { id: blank.id }, context)
  assert.deepEqual(original.blocks.map(block => runText(block.runs)), ['Retired first', 'Retired second', 'Cover', 'Home', '', 'End'])
  assert.equal(readDocumentReview(original, context, true).items.length, 0)
})

test('repeated paragraphs and moved text compare deterministically and preserve both review branches', () => {
  for (const [before, after] of [
    [['A', 'Repeat', 'Repeat', 'Z'], ['A', 'Repeat', 'Z']],
    [['A', 'B', 'Z'], ['B', 'A', 'Z']],
    [['', 'Repeat', '', 'Repeat', 'Z'], ['', 'Repeat', 'Z']],
  ]) {
    const original = document('original', ...before)
    applyDocumentComparison(original, document('revised', ...after), 'compare', {}, context, date)
    assert.equal(text(original), after.join('\n'))
    assert.equal(text(createDocumentRevisionPreview(original, 'original')), before.join('\n'))
    const rejected = cloneModel(original)
    resolveDocumentRevisions(rejected, 'reject', { all: true }, context)
    assert.equal(text(rejected), before.join('\n'))
    resolveDocumentRevisions(original, 'accept', { all: true }, context)
    assert.equal(text(original), after.join('\n'))
  }
  const original = document('original', 'A', 'B', 'Z'), prior = cloneModel(original)
  assert.throws(() => applyDocumentComparison(original, document('revised', 'A', 'New leading', 'B', 'Z', 'New last'), 'compare', {}, context, date), /末尾/)
  assert.deepEqual(original, prior, 'an unsupported terminal mark cannot publish partial content')
})

test('mixed paragraph gaps keep paired IDs and independent inline revisions through public reopening and decisions', () => {
  for (const [before, after] of [
    [['A', 'Draft text', 'Removed paragraph', 'Z'], ['A', 'Final text', 'Z']],
    [['A', 'Two words', 'Z'], ['A', 'Two', 'words', 'Z']],
    [['A', 'Removed paragraph', 'Middle', 'Tail draft'], ['A', 'Middle', 'Tail final']],
  ]) {
    const original = document('original', ...before), revised = document('source', ...after), previous = cloneModel(original)
    const result = applyDocumentComparison(original, revised, 'compare', { reviewer: 'Mira' }, context, date)
    assert.equal(result.changed, true)
    const state = documentRevisionState(original)
    assert.ok(state.paragraphs.length); assert.ok(state.changes.length)
    assert.equal(text(original), after.join('\n'))
    assert.equal(text(createDocumentRevisionPreview(original, 'original')), before.join('\n'))
    assert.ok(state.changes.every(change => previous.blocks.some(block => block.id === change.blockId)))
    const reopened = documentFromPublicInput(documentToPublicSnapshot(original), createBlankDocument())
    assert.equal(text(createDocumentRevisionPreview(reopened, 'original')), before.join('\n'))
    resolveDocumentRevisions(reopened, 'reject', { all: true }, context)
    assert.equal(text(reopened), before.join('\n')); assert.equal(documentRevisionState(reopened).changes.length, 0)
    const accepted = cloneModel(original)
    resolveDocumentRevisions(accepted, 'accept', { all: true }, context)
    assert.equal(text(accepted), after.join('\n'))
    assert.equal(readDocumentReview(accepted, context, true).items.length, 0)
  }
})

test('combine independently revised paragraphs from both authors and enforce deleted owner ACL in snapshots and decisions', () => {
  const original = document('original', 'A', 'Remove me', 'Middle', 'End')
  const revised = document('second', 'A', 'Remove me', 'Middle', 'End')
  applyDocumentComparison(original, document('first-edited', 'A', 'Middle', 'End'), 'compare', { reviewer: 'Alice' }, context, date)
  applyDocumentComparison(revised, document('edited', 'A', 'Remove me', 'Middle', 'Inserted', 'End'), 'compare', { reviewer: 'Rae' }, context, date)
  const past = cloneModel(original)
  const combined = applyDocumentComparison(original, revised, 'combine', {}, context, date)
  assert.deepEqual(combined, { changed: true, insertions: 1, deletions: 1, acceptedExisting: 0 })
  assert.deepEqual(review(original), [['deletion', 'Alice', 'Remove me'], ['insertion', 'Rae', 'Inserted']])
  const [deleted] = readDocumentReview(original, context, true).items
  assert.equal(deleted.id, documentRevisionState(past).paragraphs[0].id)
  const accepted = cloneModel(original)
  resolveDocumentRevisions(accepted, 'accept', { id: deleted.id }, context)
  assert.deepEqual(accepted.blocks, original.blocks, 'accepting a deletion need only clear the revision')
  assert.ok(permissionTargetsForChangedParagraphRevisions(original, accepted).some(target => target.scope === 'paragraph' && target.id === 'original-1'))
  original.permissionRules = [{ id: 'hide-deleted', scope: 'paragraph', targetId: 'original-1', action: 'view', effect: 'deny', userIds: [context.userId] }]
  assert.deepEqual(review(original), [['insertion', 'Rae', 'Inserted']])
  assert.throws(() => assertDocumentSnapshotViewPermission(original, context.userId), /permission denied/i)
  assert.throws(() => resolveDocumentRevisions(original, 'reject', { id: deleted.id }, context), /permission denied/i)
  assert.equal(text(original), 'A\nMiddle\nInserted\nEnd')
})

test('normal edits cannot overwrite a pending whole paragraph or invent its metadata', () => {
  const original = document('original', 'A', 'End'), revised = document('source', 'A', 'Inserted', 'End')
  const prior = cloneModel(original)
  applyDocumentComparison(original, revised, 'compare', {}, context, date)
  const altered = cloneModel(original)
  altered.blocks[1].runs[0].text = 'silent replacement'
  assert.throws(() => reconcileDocumentRevisionsAfterEdit(original, altered, context), /先处理待定的整段/)
  const forged = cloneModel(prior)
  forged.metadata.documentRevisions = cloneModel(original.metadata.documentRevisions)
  assert.throws(() => reconcileDocumentRevisionsAfterEdit(prior, forged, context), /正式审阅事务/)
})

test('legacy note separator text is compared as a stored story with decisions and public reopening', () => {
  const original = document('original', 'Body'), revised = document('source', 'Body')
  const decoration = text => { const block = createParagraph(text); return { runs: block.runs,
    paragraphs: [{ startOffset: 0, endOffset: text.length, style: block.style }] } }
  original.noteSettings = { footnote: { startNumber: 1, continuationNotice: decoration('Continued draft') } }
  revised.noteSettings = { footnote: { startNumber: 1, continuationNotice: decoration('Continued final') } }
  const sourceBefore = cloneModel(revised)
  const result = applyDocumentComparison(original, revised, 'compare', {}, context, date)
  assert.equal(result.changed, true); assert.deepEqual(revised, sourceBefore)
  assert.equal(text(original), 'Body')
  const storyText = model => model.noteSettings.footnote.continuationNotice.blocks.map(block => runText(block.runs)).join('\n')
  assert.equal(storyText(original), 'Continued final')
  const state = documentRevisionState(original)
  assert.equal(state.changes.length, 2)
  assert.ok(state.changes.every(change => original.noteSettings.footnote.continuationNotice.blocks.some(block => block.id === change.blockId)))
  const reopened = documentFromPublicInput(documentToPublicSnapshot(original), createBlankDocument())
  assert.equal(storyText(createDocumentRevisionPreview(reopened, 'original')), 'Continued draft')
  const accepted = cloneModel(reopened)
  resolveDocumentRevisions(accepted, 'accept', { all: true }, context)
  assert.equal(storyText(accepted), 'Continued final'); assert.equal(documentRevisionState(accepted).changes.length, 0)
  resolveDocumentRevisions(reopened, 'reject', { all: true }, context)
  assert.equal(storyText(reopened), 'Continued draft'); assert.equal(text(reopened), 'Body')
})

test('separator ownership changes and note numbering changes are still rejected atomically', () => {
  const original = document('original', 'Body'), revised = document('source', 'Body')
  const block = createParagraph('Notice'), content = { blocks: [block], runs: block.runs,
    paragraphs: [{ startOffset: 0, endOffset: 6, style: block.style }] }
  original.noteSettings = { footnote: { startNumber: 1, continuationNotice: cloneModel(content) } }
  revised.noteSettings = { footnote: { startNumber: 2, continuationNotice: cloneModel(content) } }
  const before = cloneModel(original)
  assert.throws(() => applyDocumentComparison(original, revised, 'compare', {}, context, date), /页面|设置|所有权/)
  assert.deepEqual(original, before)
  revised.noteSettings.footnote.startNumber = 1
  delete revised.noteSettings.footnote.continuationNotice
  assert.throws(() => applyDocumentComparison(original, revised, 'compare', {}, context, date), /故事区/)
  assert.deepEqual(original, before)
})


test('cell section provenance permits matching tables while differing retained section properties reject atomically', () => {
  const original = tableDocument('original', 'First draft', 'Second'), revised = tableDocument('revised', 'First final', 'Second')
  const represent = model => documentFromPublicInput(documentToPublicSnapshot(model), { ...createBlankDocument(), id: model.id })
  const left = represent(original.model), right = represent(revised.model)
  const leftCell = tableForBlock(left.blocks[1]).rows[0].cells[0], rightCell = tableForBlock(right.blocks[1]).rows[0].cells[0]
  assert.notEqual(leftCell.style.univerBodyCellSectionSource.sectionId, rightCell.style.univerBodyCellSectionSource.sectionId)
  rightCell.style.univerBodyCellSectionSource.customRetainedProperty = { value: 'must survive' }
  const before = structuredClone(left)
  assert.throws(() => applyDocumentComparison(left, right, 'compare', {}, context, date), /表格结构或格式不同/)
  assert.deepEqual(left, before)
  leftCell.style.univerBodyCellSectionSource.customRetainedProperty = { value: 'must survive' }
  assert.equal(applyDocumentComparison(left, right, 'compare', {}, context, date).changed, true)
  assert.deepEqual(tableForBlock(left.blocks[1]).rows[0].cells[0].style.univerBodyCellSectionSource.customRetainedProperty,
    { value: 'must survive' })
  resolveDocumentRevisions(left, 'reject', { all: true }, context)
  assert.deepEqual(cellTexts(left), ['First draft', 'Second'])
})


test('comparison transfers positioned tab formatting without retaining foreign style identities', () => {
  for (const mode of ['direct', 'inherited', 'cleared']) {
    const original = document('original', 'A😀B'), revised = document('revised', '')
    const tab = createRun('\t'), declaration = { alignment: 3, relativeTo: 'indent', leader: 6 }
    tab.metadata = { univerTextStyleResolution: { version: 1, inherited: { positionedTab: declaration } },
      ...(mode === 'inherited' ? {} : { univerTextStyle: { positionedTab: mode === 'cleared' ? null : declaration } }) }
    revised.blocks[0].runs = [createRun('A😀'), tab, createRun('B')]
    applyDocumentComparison(original, revised, 'compare', { granularity: 'character' }, context, date)
    const accepted = cloneModel(original)
    resolveDocumentRevisions(accepted, 'accept', { all: true }, context)
    const inserted = accepted.blocks[0].runs.find(run => run.text === '\t')
    assert.deepEqual(inserted.metadata.univerTextStyle.positionedTab, mode === 'cleared' ? null : declaration)
    assert.equal(inserted.metadata.univerTextStyleResolution, undefined)
    assert.notEqual(inserted.id, tab.id)
    resolveDocumentRevisions(original, 'reject', { all: true }, context)
    assert.equal(text(original), 'A😀B')
  }
})
