// Deferred native DTO/domain/history contracts. Native package parsing has separate Rust drafts.
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FDocument } from '../src/api/facade.ts'
import { normalizeDocument } from '../src/parser/documentNormalizer.ts'
import { normalizeDocumentStructures } from '../src/parser/documentStructures.ts'
import { createParagraph, createTable, findDocumentBlock, runText } from '../src/features/document/model/document-model.ts'
import { documentHeadingVisibility } from '../src/features/document/headings/heading-collapse.ts'
import { projectDocumentStoryBlocks } from '../src/features/document/model/document-story-blocks.ts'
import { EMPTY_SECTION_HEADER_FOOTER } from '../src/features/document/services/section-header-footer.ts'
import { nativeStructureFixture, nativeStructureEnvelope, copy } from './fixtures/document-native-structures.mjs'

test('all four property descriptors restore the current live child objects and source inputs remain unchanged', () => {
  for (const kind of ['columns', 'quote', 'callout', 'code']) {
    const { model, control, groups } = nativeStructureFixture(kind), source = copy(control.metadata.officeStructure)
    const text = kind === 'columns' ? groups[1][0] : groups.at(-1)[0]
    text.runs[0].text = 'Externally edited 😀 native text'
    const report = normalizeDocumentStructures(model), root = model.blocks[0]
    assert.deepEqual(report.restored, [{ blockId: kind, kind }]); assert.deepEqual(report.retained, [])
    assert.equal(root.type, kind); assert.equal(findDocumentBlock(model, text.id), text)
    assert.equal(runText(text.runs), 'Externally edited 😀 native text')
    assert.deepEqual(control.metadata.officeStructure, source); assert.deepEqual(model.contentControls, [])
    const provenance = root.metadata.officeStructureNative
    assert.equal(provenance.version, 1); assert.equal(provenance.table.rows[0].cells[0].blocks, undefined)
    assert.equal(provenance.author.children, undefined); assert.equal(provenance.author.runs, undefined)
    assert.equal(JSON.stringify(provenance).includes('Externally edited'), false)
    assert.equal(root.metadata.officeStructureBoundary.alias, 'Native boundary alias')
    assert.match(root.metadata.officeStructureBoundary.rawSdtPr, /f:value="keep"/)
  }
})

test('the actual normalizer hydrates ordinary native SDTs before restoring all four container kinds', () => {
  for (const kind of ['columns', 'quote', 'callout', 'code']) {
    const { envelope } = nativeStructureEnvelope(kind), before = copy(envelope)
    const model = normalizeDocument(envelope)
    assert.equal(model.blocks[0].type, kind); assert.equal(model.metadata.nativeContentControlSource.hydratedCount, 1)
    assert.equal(model.metadata.nativeContentControlSource.unmapped.length, 0); assert.equal(model.metadata.nativeStructureSource.restored.length, 1)
    assert.deepEqual(envelope, before); assert.equal(model.modified, false)
  }
})

test('external column widths, margins and minimum height update only their managed author properties', () => {
  const { model, table } = nativeStructureFixture('columns')
  table.columnWidths = [360, 120]; table.rows[0].height = 96
  table.rows[0].cells[0].style.margin.right = 24; table.rows[0].cells[1].style.margin.left = 24
  normalizeDocumentStructures(model)
  const config = model.blocks[0].columns
  assert.deepEqual(config.columns.map(column => column.widthRatio), [344 / 448 * 2, 104 / 448 * 2]); assert.equal(config.gap, 32); assert.equal(config.minHeight, 96)
  assert.equal(config.layout, 'fixed'); assert.equal(config.responsive, 'shrink')
})

test('external quote and callout appearance and icon changes use the current native values', () => {
  const quote = nativeStructureFixture('quote'); quote.table.style.borders.left.color = '#135790'; normalizeDocumentStructures(quote.model)
  assert.equal(quote.model.blocks[0].metadata.quoteStyle.lineColor, '#135790')
  const callout = nativeStructureFixture('callout'); callout.groups[0][0].runs[0].text = '🦊'; callout.table.style.fill = '#abcdef'
  callout.table.style.borders.left = { width: 2, color: '#246810', style: 'dot', nativeAuthorHint: 'keep' }
  normalizeDocumentStructures(callout.model)
  assert.equal(callout.model.blocks[0].callout.icon, '🦊'); assert.equal(callout.model.blocks[0].callout.backgroundColor, '#abcdef')
  assert.equal(callout.model.blocks[0].callout.borderStyle, 'dotted'); assert.equal(callout.model.blocks[0].callout.borderWidth, 2)
  assert.equal(callout.model.blocks[0].metadata.officeStructureNative.table.style.borders.left.nativeAuthorHint, 'keep')
})

test('nested restored containers keep current headings and their existing collapse projection', () => {
  const outer = nativeStructureFixture('quote', 'outer'), inner = nativeStructureFixture('code', 'inner')
  const heading = { ...createParagraph('Heading'), id: 'heading', type: 'heading', level: 1, metadata: { headingCollapsed: true } }
  const child = { ...createParagraph('Hidden real text'), id: 'heading-child' }
  inner.groups.at(-1).push(heading, child); inner.groups[0].push({ ...createParagraph('3'), id: 'line3' }, { ...createParagraph('4'), id: 'line4' })
  outer.groups[0].push(inner.proxy); outer.model.contentControls.push(inner.control)
  normalizeDocumentStructures(outer.model)
  assert.equal(findDocumentBlock(outer.model, 'inner').type, 'code'); assert.equal(findDocumentBlock(outer.model, 'heading'), heading)
  assert.equal(documentHeadingVisibility(outer.model).hiddenOwners.get('heading-child'), 'heading')
})

test('native child tables images and fields keep their actual objects and metadata after container restoration', () => {
  const { model, groups } = nativeStructureFixture('quote')
  const table = createTable(1, 1), paragraph = { ...createParagraph('42'), id: 'field', metadata: { documentTextFields: { version: 1,
    fields: [{ id: 'answer', field: 'DOCVARIABLE', instruction: 'DOCVARIABLE answer', startOffset: 0, endOffset: 2 }] } } }
  table.rows[0].cells[0].blocks = [paragraph]
  const nested = { ...createParagraph(''), id: 'nested-table', type: 'table', runs: [], metadata: { table } }
  const image = { ...createParagraph(''), id: 'image', type: 'image', runs: [], metadata: { image: { src: 'data:image/png;base64,AA==', width: 16, height: 16 } } }
  groups[0].push(nested, image)
  normalizeDocumentStructures(model)
  assert.equal(findDocumentBlock(model, 'nested-table'), nested); assert.equal(findDocumentBlock(model, 'field'), paragraph); assert.equal(findDocumentBlock(model, 'image'), image)
  assert.equal(paragraph.metadata.documentTextFields.fields[0].instruction, 'DOCVARIABLE answer')
})

test('authored outer and inner content controls retain parents, whole block ranges and properties', () => {
  const { model, control, proxy, groups } = nativeStructureFixture('callout')
  const outer = { id: 'outer', type: 'richText', placement: 'block', blockId: groups[0][0].id, startOffset: 0, endOffset: 2,
    blockRange: { blockIds: [proxy.id] }, tag: 'user-outer', alias: 'User alias', lock: 'sdtLocked' }
  const inner = { id: 'inner', type: 'richText', placement: 'inline', blockId: groups[1][0].id, startOffset: 0, endOffset: 3,
    parentId: control.id, tag: 'user-inner', lock: 'contentLocked' }
  control.parentId = outer.id; model.contentControls.push(outer, inner)
  normalizeDocumentStructures(model)
  assert.deepEqual(model.contentControls.map(control => control.id), ['outer', 'inner']); assert.equal(inner.parentId, 'outer')
  assert.deepEqual(outer.blockRange.blockIds, ['callout']); assert.equal(outer.tag, 'user-outer'); assert.equal(outer.lock, 'sdtLocked')
  assert.equal(outer.blockId, 'callout-p'); assert.equal(inner.lock, 'contentLocked')
})

test('a locked native boundary remains a real content control so hydration cannot bypass its locks', () => {
  const { model, control, proxy } = nativeStructureFixture('quote'); control.lock = 'sdtContentLocked'
  const report = normalizeDocumentStructures(model)
  assert.equal(model.blocks[0], proxy); assert.equal(model.contentControls[0], control); assert.equal(report.restored.length, 0)
  assert.match(report.retained[0].reason, /锁/)
})

test('missing or invalidated authored source retains the current table and ordinary source control', () => {
  for (const mutation of [control => delete control.metadata.officeStructure, control => control.metadata.officeStructure.version = 2]) {
    const { model, control, proxy } = nativeStructureFixture('quote'); mutation(control)
    const before = copy(model), report = normalizeDocumentStructures(model)
    assert.equal(model.blocks[0], proxy); assert.equal(report.restored.length, 0); assert.equal(report.retained.length, 1)
    assert.deepEqual(model.blocks, before.blocks)
    assert.deepEqual(model.contentControls.map(({ startNoteReferenceCount, endNoteReferenceCount, ...control }) => {
      assert.equal(startNoteReferenceCount, 0); assert.equal(endNoteReferenceCount, 0); return control
    }), before.contentControls)
  }
  const invalid = nativeStructureFixture('quote')
  invalid.control.blockRange.blockIds.push('other')
  const blocks = copy(invalid.model.blocks)
  assert.throws(() => normalizeDocumentStructures(invalid.model), /块身份不连续|块已删除/)
  assert.deepEqual(invalid.model.blocks, blocks)
})

test('changed row topology and user row ownership keep the current native table', () => {
  for (const mutate of [({ table }) => table.rows.push(copy(table.rows[0])), ({ table }) => table.rows[0].cells[0].rowSpan = 2,
    ({ model, table, proxy, groups }) => model.contentControls.push({ id: 'row-owner', type: 'richText', placement: 'row', blockId: groups[0][0].id,
      startOffset: 0, endOffset: 3, tableRowRange: { tableId: proxy.id, rowIds: [table.rows[0].id] } })]) {
    const fixture = nativeStructureFixture('quote'); mutate(fixture)
    const report = normalizeDocumentStructures(fixture.model)
    assert.equal(fixture.model.blocks[0], fixture.proxy); assert.equal(report.restored.length, 0)
  }
})

test('edited native line numbers are retained and editable callout icon text maps without losing extra content', () => {
  for (const kind of ['code', 'callout']) {
    const fixture = nativeStructureFixture(kind)
    fixture.groups[0][0].runs[0].text = 'Author added gutter content'
    const before = copy(fixture.model.blocks), report = normalizeDocumentStructures(fixture.model)
    if (kind === 'code') { assert.equal(report.restored.length, 0); assert.deepEqual(fixture.model.blocks, before) }
    else { assert.equal(report.restored.length, 1); assert.equal(fixture.model.blocks[0].callout.icon, 'Author added gutter content') }
  }
  const fixture = nativeStructureFixture('callout'); fixture.groups[0].push({ ...createParagraph('Additional authored paragraph'), id: 'added' })
  normalizeDocumentStructures(fixture.model); assert.equal(fixture.model.blocks[0].type, 'table')
})

test('gutter hyperlinks, native bookmarks, note references and partial user controls are never stripped', () => {
  const mutations = [fixture => { fixture.groups[0][0].runs[0].metadata = { link: 'https://example.test' } },
    fixture => { fixture.groups[0][0].metadata.source = { details: { bookmarks: [{ name: 'AuthorBookmark' }] } } },
    fixture => { fixture.groups[0][0].runs[0].metadata = { noteReference: { id: 'note' } } },
    fixture => fixture.model.contentControls.push({ id: 'user', type: 'richText', placement: 'inline', blockId: fixture.groups[0][0].id, startOffset: 0, endOffset: 1 })]
  for (const mutate of mutations) {
    const fixture = nativeStructureFixture('code'); mutate(fixture); const before = copy(fixture.model.blocks)
    normalizeDocumentStructures(fixture.model); assert.deepEqual(fixture.model.blocks, before); assert.equal(fixture.model.blocks[0].type, 'table')
  }
})

test('header locks rebase by actual paragraph identity when decorator paragraphs leave the native tree', () => {
  const { model, proxy, groups } = nativeStructureFixture('callout')
  const content = projectDocumentStoryBlocks({ blocks: [proxy], runs: [], paragraphs: [], locks: [{ id: 'lock', lock: 'contentLocked', startOffset: 4, endOffset: 6 }] }).content
  model.blocks = [createParagraph('Body')]; model.sectionHeaderFooters = { first: { ...EMPTY_SECTION_HEADER_FOOTER, header: runText(content.runs), storyContent: { header: content } } }
  normalizeDocumentStructures(model)
  const header = model.sectionHeaderFooters.first.storyContent.header
  assert.equal(header.blocks[0].type, 'callout'); assert.equal(header.blocks[0].children[0], groups[1][0])
  assert.deepEqual(header.locks, [{ id: 'lock', lock: 'contentLocked', startOffset: 1, endOffset: 3 }])
  assert.equal(model.sectionHeaderFooters.first.header, 'Callout text')
})

test('legacy locks with endpoints in a decorator retain that real native object and its lock', () => {
  const { model, proxy } = nativeStructureFixture('code')
  const content = projectDocumentStoryBlocks({ blocks: [proxy], runs: [], paragraphs: [], locks: [{ id: 'number', lock: 'contentLocked', startOffset: 0, endOffset: 1 }] }).content
  model.blocks = [createParagraph('Body')]; model.footnotes = { note: { id: 'note', text: '', content } }
  const report = normalizeDocumentStructures(model)
  assert.equal(content.blocks[0], proxy); assert.equal(report.restored.length, 0); assert.deepEqual(content.locks, [{ id: 'number', lock: 'contentLocked', startOffset: 0, endOffset: 1 }])
})

test('malformed ownership and source property contracts fail before stale content can be restored', () => {
  const duplicate = nativeStructureFixture('quote'); duplicate.model.contentControls.push({ ...copy(duplicate.control), id: 'duplicate' })
  assert.throws(() => normalizeDocumentStructures(duplicate.model), /同一布局表格/)
  for (const mutate of [fixture => fixture.control.metadata.officeStructure.block.style.align = 'invalid',
    fixture => fixture.control.metadata.officeStructure.block.children = [], fixture => fixture.control.metadata.officeStructure.block.level = NaN]) {
    const fixture = nativeStructureFixture('quote'); mutate(fixture); assert.throws(() => normalizeDocumentStructures(fixture.model), TypeError)
  }
})

test('imported code editing keeps native property provenance through undo redo and public snapshot reopen', () => {
  const { model } = nativeStructureFixture('code'); normalizeDocumentStructures(model)
  const provenance = copy(model.blocks[0].metadata), studio = new OfficeStudio({ document: model, currentUserId: 'editor' }); let reopened
  try {
    studio.activateDocument(model.id); const api = new FDocument(studio, model.id)
    assert.equal(api.getCode('code').setText('Edited native code\nnext'), true)
    assert.equal(api.getCode('code').getText(), 'Edited native code\nnext')
    api.undo(); assert.equal(api.getCode('code').getText(), 'a😀b\n  c'); api.redo()
    const snapshot = copy(api.save()); reopened = new OfficeStudio({ document: snapshot, currentUserId: 'editor' }); reopened.activateDocument(model.id)
    const next = new FDocument(reopened, model.id)
    assert.equal(next.getCode('code').getText(), 'Edited native code\nnext')
    assert.deepEqual(next.getModel().blocks[0].metadata.officeStructureBoundary, provenance.officeStructureBoundary)
    assert.deepEqual(next.getModel().blocks[0].metadata.officeStructureNative, provenance.officeStructureNative)
  } finally { reopened?.dispose(); studio.dispose() }
})
