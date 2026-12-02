import assert from 'node:assert/strict'
import { test } from 'vitest'
import { OfficeServerClient } from '../src/features/collaboration/office-server-client.ts'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FWorkbook } from '../src/api/facade.ts'
import { workbookFromInput } from '../src/api/model-utils.ts'
import { decodeOfficeServerEmbedding, OFFICE_EMBEDDED_SHEET_DRAWING, OFFICE_EMBEDDED_SHEET_TAB, readOfficeEmbeddedDocBlock, readOfficeEmbeddedSheetDrawing, readOfficeEmbeddedSheetTab } from '../src/features/collaboration/office-server-embedding.ts'
import { createSheetShape } from '../src/features/sheet-shapes/sheet-shape-authoring.ts'
import { SHEET_SHAPE_COMMANDS } from '../src/api/sheet-shape-commands.ts'
import { WORKSHEET_LIFECYCLE_COMMANDS } from '../src/features/sheet-workbench/sheet-worksheet-lifecycle.ts'
import { restoreNativeDocumentEmbedAnchors, restoreNativeSheetEmbedTabs } from '../src/parser/office-embedding-interop.ts'
import { createBlankDocument } from '../src/domain/model.ts'
import { readOfficeEmbeddedSnapshot } from '../src/domain/office-embedded-snapshot.ts'
import { openStoredOfficeEmbedding } from '../src/features/collaboration/office-embedded-snapshot.ts'
import { createParagraph } from '../src/features/document/model/document-model.ts'
import { documentStoredBlockHosts } from '../src/features/document/model/document-block-host.ts'

const reference = { embeddingId: 'live', childId: 'child', mode: 'reference' }
const snapshot = { embeddingId: 'pinned', childId: 'workbook', mode: 'snapshot', childRevision: 4 }
const copy = { ...snapshot, snapshot: { kind: 'workbook', id: 'workbook', sheets: [] } }

test('the directory has reference metadata and a snapshot body is tied to the child identity', () => {
  assert.deepEqual(decodeOfficeServerEmbedding(copy), snapshot)
  assert.deepEqual(decodeOfficeServerEmbedding(copy, true), copy)
  assert.deepEqual(decodeOfficeServerEmbedding({ ...reference, childRevision: null, snapshot: null }, true), reference)
  assert.throws(() => decodeOfficeServerEmbedding(snapshot, true), { code: 'PROTOCOL_INVALID' })
  assert.throws(() => decodeOfficeServerEmbedding({ ...copy, snapshot: { ...copy.snapshot, id: 'parent' } }, true), { code: 'PROTOCOL_INVALID' })
})

test('fetches the pinned model only when opening it and verifies the server confirmation identity', async () => {
  const calls = []
  const client = new OfficeServerClient({ baseUrl: 'https://example.com', token: () => 'fixture-token',
    fetch: async (target, request) => {
      calls.push([request.method, target.pathname])
      if (request.method === 'DELETE') return new Response(null, { status: 204 })
      if (request.method === 'PUT') return Response.json({ ...reference, childId: 'incorrect' })
      if (target.pathname.endsWith('/embedding-catalog')) return Response.json({ protocolVersion: 1, embeddings: [reference, snapshot] })
      return Response.json(copy)
    },
  })
  try {
    assert.deepEqual(await client.embeddingCatalog('parent'), [reference, snapshot])
    assert.deepEqual(await client.embedding('parent', 'pinned'), copy)
    await assert.rejects(client.setEmbedding('parent', reference), { code: 'PROTOCOL_INVALID' })
    await client.removeEmbedding('parent', 'pinned')
    assert.deepEqual(calls, [
      ['GET', '/api/v1/units/parent/embedding-catalog'],
      ['GET', '/api/v1/units/parent/embeddings/pinned'],
      ['PUT', '/api/v1/units/parent/embeddings/live'],
      ['DELETE', '/api/v1/units/parent/embeddings/pinned'],
    ])
  } finally { client.dispose() }
})

test('a marked sheet is stored as an ordinary author tab through history and the synchronized snapshot', () => {
  const studio = new OfficeStudio()
  try {
    const unitId = studio.activeWorkbookId
    const data = { version: 1, embeddingId: 'reference', childId: 'document' }
    const marked = { id: 'embedded-tab', name: '嵌入文档', metadata: { [OFFICE_EMBEDDED_SHEET_TAB]: data } }
    assert.equal(studio.executeCommandSync(WORKSHEET_LIFECYCLE_COMMANDS.insert, { unitId, sheet: marked }), true)
    const find = workbook => workbook.sheets.find(sheet => sheet.id === marked.id)
    assert.equal(studio.getWorkbookModel(unitId).activeSheetId, marked.id)
    assert.deepEqual(readOfficeEmbeddedSheetTab(find(studio.getSynchronizedContent(unitId)).metadata), data)
    assert.equal(studio.undo('workbook', unitId), true)
    assert.equal(find(studio.getWorkbookModel(unitId)), undefined)
    assert.equal(studio.redo('workbook', unitId), true)
    assert.deepEqual(readOfficeEmbeddedSheetTab(find(studio.getWorkbookModel(unitId)).metadata), data)
    const publicSnapshot = new FWorkbook(studio, unitId).getSnapshot()
    assert.deepEqual(readOfficeEmbeddedSheetTab(find(workbookFromInput(publicSnapshot)).metadata), data)
    assert.equal(readOfficeEmbeddedSheetTab({ [OFFICE_EMBEDDED_SHEET_TAB]: { ...data, version: 2 } }), undefined)
  } finally { studio.dispose() }
})

test('validates a bounded target projection and rejects conflicting worksheet identities', async () => {
  const worksheets = [{ subUnitId: 'worksheet-1', name: 'Source' }]
  const client = new OfficeServerClient({ baseUrl: 'https://example.test', token: () => 'fixture',
    fetch: async target => {
      assert.equal(target.pathname, '/api/v1/units/parent/embeddings/live/display-targets')
      return Response.json({ protocolVersion: 1, unitId: 'parent', embedding: reference, worksheets })
    },
  })
  try {
    assert.deepEqual(await client.embeddingTargets('parent', 'live'), {
      embedding: reference, worksheets: [{ value: 'worksheet-1', label: 'Source' }],
    })
    worksheets.push({ subUnitId: 'worksheet-1', name: 'Other' })
    await assert.rejects(client.embeddingTargets('parent', 'live'), { code: 'PROTOCOL_INVALID' })
  } finally { client.dispose() }
})

test('a Docs embed splits a paragraph and the block persists through undo, redo and the author snapshot', () => {
  const studio = new OfficeStudio()
  try {
    const unitId = studio.activeDocumentId
    const initial = studio.getDocumentModel(unitId).blocks[0]
    const at = (id, offset) => ({ anchor: { blockId: id, offset }, focus: { blockId: id, offset } })
    studio.executeDocumentEditorCommand(unitId, { id: 'doc.command.insert-text', text: 'LeftRight' }, at(initial.id, 0))
    const anchor = { version: 1, embeddingId: 'child-ref', childId: 'book' }
    assert.equal(studio.executeDocumentEditorCommand(unitId, { id: 'doc.command.insert-embedded-unit', blockId: 'embed', anchor }, at(initial.id, 4)).changed, true)
    const blocks = studio.getSynchronizedContent(unitId).blocks
    assert.equal(blocks[0].runs.map(run => run.text).join(''), 'Left')
    assert.equal(blocks[2].runs.map(run => run.text).join(''), 'Right')
    assert.deepEqual(readOfficeEmbeddedDocBlock(blocks[1].metadata), anchor)
    assert.equal(studio.undo('document', unitId), true)
    assert.equal(studio.getDocumentModel(unitId).blocks.some(block => block.id === 'embed'), false)
    assert.equal(studio.redo('document', unitId), true)
    assert.deepEqual(readOfficeEmbeddedDocBlock(studio.getDocumentModel(unitId).blocks[1].metadata), anchor)
  } finally { studio.dispose() }
})

test('a floating embed keeps its attached worksheet placement and payload in ordinary drawing history', () => {
  const studio = new OfficeStudio()
  try {
    const unitId = studio.activeWorkbookId
    const sheetId = studio.getWorkbookModel(unitId).activeSheetId
    const placement = { kind: 'position', from: { row: 2, column: 2, rowOffset: 3, columnOffset: 4 }, width: 320, height: 128 }
    const shape = createSheetShape(sheetId, { id: 'embed-drawing', preset: 'roundRect', width: 320, height: 128, placement })
    const anchor = { version: 1, embeddingId: 'child-ref', childId: 'doc' }
    shape.metadata = { [OFFICE_EMBEDDED_SHEET_DRAWING]: anchor }
    assert.equal(studio.executeCommandSync(SHEET_SHAPE_COMMANDS.insert, { unitId, sheetId, shapes: [shape] }), true)
    const drawing = () => studio.getSynchronizedContent(unitId).sheets.find(sheet => sheet.id === sheetId).shapes?.find(shape => shape.id === 'embed-drawing')
    assert.deepEqual(JSON.parse(JSON.stringify(drawing().placement)), placement)
    assert.deepEqual(readOfficeEmbeddedSheetDrawing(drawing().metadata), anchor)
    assert.equal(studio.undo('workbook', unitId), true)
    assert.equal(drawing(), undefined)
    assert.equal(studio.redo('workbook', unitId), true)
    assert.deepEqual(readOfficeEmbeddedSheetDrawing(drawing().metadata), anchor)
  } finally { studio.dispose() }
})

test('Office carrier restoration requires the current bookmark or all worksheet-local chunks', () => {
  const anchor = { version: 1, embeddingId: '表格😀'.repeat(10), childId: 'source-workbook',
    parentUnitId: 'source-parent', displayTarget: { subUnitId: 'source-sheet' } }
  const document = createBlankDocument()
  const marker = 'office_embed_v1_1'
  document.blocks[0].metadata.source = { details: { bookmarks: [{ name: marker }] } }
  restoreNativeDocumentEmbedAnchors(document, { [marker]: anchor })
  assert.deepEqual(readOfficeEmbeddedDocBlock(document.blocks[0].metadata), anchor)

  const workbook = workbookFromInput({ id: 'book', sheets: [{ id: 'sheet', name: 'Mapped' }] })
  const sheet = workbook.sheets[0]
  const raw = Buffer.from(JSON.stringify(anchor)).toString('base64')
  const chunks = raw.match(/.{1,160}/g)
  const names = chunks.map((text, index) =>
    ({ sheet: sheet.name, name: '_OfficeStudio_EmbeddedTab_V1_0' + (index + 1) + '_0' + chunks.length, refersTo: '="' + text + '"' }))
  const namedRange = { sheet: sheet.name, name: 'ActualRange', refersTo: 'A1:B2' }
  assert.deepEqual(restoreNativeSheetEmbedTabs(workbook.sheets, [names[0]]), [])
  assert.equal(readOfficeEmbeddedSheetTab(sheet.metadata), undefined)
  assert.deepEqual(restoreNativeSheetEmbedTabs(workbook.sheets, [namedRange, ...names.reverse()]), [namedRange])
  assert.deepEqual(readOfficeEmbeddedSheetTab(sheet.metadata), anchor)
})

test('a pinned copy survives author history and opens without any connected service', async () => {
  const studio = new OfficeStudio()
  try {
    const child = createBlankDocument()
    child.id = 'offline-child'
    child.blocks[0].runs[0].text = 'Pinned 😀'
    const snapshot = { revision: 7, model: JSON.parse(JSON.stringify(child)) }
    const anchor = { version: 1, embeddingId: 'pinned', childId: child.id, snapshot }
    const unitId = studio.activeWorkbookId
    studio.executeCommandSync(WORKSHEET_LIFECYCLE_COMMANDS.insert, {
      unitId, sheet: { id: 'offline-tab', name: 'Snapshot', metadata: { [OFFICE_EMBEDDED_SHEET_TAB]: anchor } },
    })
    assert.equal(studio.undo('workbook', unitId), true)
    assert.equal(studio.redo('workbook', unitId), true)
    const tab = studio.getWorkbookModel(unitId).sheets.find(sheet => sheet.id === 'offline-tab')
    const stored = readOfficeEmbeddedSheetTab(tab.metadata)
    assert.deepEqual(stored.snapshot, snapshot)
    const view = await openStoredOfficeEmbedding(studio, unitId, stored)
    assert.equal(view.mode, 'snapshot')
    assert.equal(view.revision, 7)
    assert.equal(view.model.blocks[0].runs[0].text, 'Pinned 😀')
    view.dispose()
    assert.equal(view.active.value, false)
  } finally { studio.dispose() }
})

test('portable snapshots reject cyclic, mismatched and non-JSON author data', () => {
  const model = { id: 'child', kind: 'document', page: {}, blocks: [] }
  assert.ok(readOfficeEmbeddedSnapshot({ revision: 2, model }, 'child'))
  assert.equal(readOfficeEmbeddedSnapshot({ revision: 2, model }, 'other'), undefined)
  assert.equal(readOfficeEmbeddedSnapshot({ revision: -1, model }, 'child'), undefined)
  assert.equal(readOfficeEmbeddedSnapshot({ revision: 0, model: { ...model, illegal: NaN } }, 'child'), undefined)
  const cyclic = { ...model }
  cyclic.self = cyclic
  assert.equal(readOfficeEmbeddedSnapshot({ revision: 0, model: cyclic }, 'child'), undefined)
})

test('native embed markers restore in every stored story, ordinary note and active or dormant note decoration', () => {
  const document = createBlankDocument(), registry = {}, expected = new Map()
  const story = id => {
    const block = createParagraph('Object'); block.id = id
    const marker = 'office_embed_v1_' + (expected.size + 1)
    const anchor = { version: 1, embeddingId: 'embed-' + id, childId: 'child-' + id }
    block.metadata.source = { details: { bookmarks: [{ name: marker }] } }
    expected.set(id, anchor); registry[marker] = anchor
    return { blocks: [block], runs: [], paragraphs: [] }
  }
  document.blocks = story('body').blocks
  document.sectionHeaderFooters = { first: { storyContent: { defaultHeader: story('header'), evenFooter: story('footer') } } }
  document.footnotes = { '4': { id: '4', content: story('footnote') } }
  document.endnotes = { '8': { id: '8', content: story('endnote') } }
  const dormant = story('dormant')
  dormant.metadata = { univerNoteDecorationSource: { version: 1, kind: 'footnote', type: 'continuationNotice', noteId: 'dormant-note' } }
  document.noteSettings = {
    footnote: { separator: story('separator'), continuationSeparator: story('continuation'),
      metadata: { officeDormantNoteDecorations: { version: 1, contents: [dormant] } } },
    endnote: { continuationNotice: story('notice') },
  }
  const foreign = createParagraph('unregistered'); foreign.id = 'foreign'
  foreign.metadata.source = { details: { bookmarks: [{ name: 'not-an-embed' }] } }
  document.blocks.push(foreign)
  restoreNativeDocumentEmbedAnchors(document, registry)
  const restored = [document.blocks, ...documentStoredBlockHosts(document).map(host => host.blocks)].flat()
  for (const [id, anchor] of expected) assert.deepEqual(readOfficeEmbeddedDocBlock(restored.find(block => block.id === id).metadata), anchor)
  assert.equal(readOfficeEmbeddedDocBlock(foreign.metadata), undefined)
  assert.equal(restored.filter(block => readOfficeEmbeddedDocBlock(block.metadata)).length, expected.size)
})
