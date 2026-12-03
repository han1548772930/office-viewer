import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FDocument } from '../src/api/facade.ts'
import { createParagraph, createTable, collapsedSelection, findDocumentBlock, runText, textTargets } from '../src/features/document/model/document-model.ts'
import { layoutDocument } from '../src/features/document/layout/document-layout.ts'
import { documentEmbeddedBlockHeight, documentEmbeddedLayoutFrames, documentEmbeddedViewportFrames,
  DOCUMENT_EMBEDDED_LAYOUT } from '../src/features/document/layout/document-embedded-layout.ts'
import { OFFICE_EMBEDDED_DOC_BLOCK } from '../src/domain/office-embedded-anchor.ts'
import { FEmbedHostSurface } from '../src/domain/office-embed.ts'
import { readOfficeEmbedResource, writeOfficeEmbedResource } from '../src/features/embedding/office-embed-model.ts'
import { documentSelectionClipboardData } from '../src/features/document/services/document-clipboard.ts'
import { readDocumentRichClipboardPayload } from '../src/features/document/services/document-clipboard-payload.ts'
import { createDocumentTableViewSelection } from '../src/features/document/model/document-table-selection.ts'
import { insertDocumentNote, deleteDocumentNote } from '../src/features/document/notes/document-note-editing.ts'
import { setDocumentNoteSettings } from '../src/features/document/notes/document-note-settings.ts'
import { replaceDocumentRange } from '../src/features/document/services/document-facade.ts'
import { prepareDocumentTableMutation } from '../src/features/document/commands/table-mutations.ts'
import { executeDocumentCommand } from '../src/features/document/commands/document-commands.ts'
import { documentTextFieldParagraphs, documentTextFieldRanges, documentTextFields, setDocumentTextFields } from '../src/features/document/model/document-text-fields.ts'
import { projectDocumentStoryBlocks } from '../src/features/document/model/document-story-blocks.ts'
import { applyDocumentBlockHostModel, documentModelForBlockHost } from '../src/features/document/services/document-block-host.ts'
import { createDocumentThreadComment } from '../src/features/document/comments/thread-comments.ts'
import { applySectionHeaderFooter, EMPTY_SECTION_HEADER_FOOTER, resolveSectionHeaderFooter } from '../src/features/document/services/section-header-footer.ts'
import { replaceStoryRange, storyBuffer } from '../src/features/document/services/story-editor.ts'

const measurer = { measure: text => Array.from(text).length * 10 }
const paragraph = (id, text = id) => ({ ...createParagraph(text), id })
const embed = (id = 'embed', height, label = '嵌入表格') => ({ ...paragraph(id, label), metadata: {
  [OFFICE_EMBEDDED_DOC_BLOCK]: { version: 1, embeddingId: id + '-relation', childId: 'child-book' },
  ...(height === undefined ? {} : { [DOCUMENT_EMBEDDED_LAYOUT]: { height } }),
} })
const modelWith = blocks => ({ ...createBlankDocument(), id: 'embedded-layout', blocks,
  page: { width: 500, height: 700, marginLeft: 48, marginRight: 48, marginTop: 80, marginBottom: 80 } })
const context = { documentId: 'embedded-layout', userId: 'editor' }
const tableBlock = (id, children) => {
  const table = createTable(1, 1); table.rows[0].cells[0].blocks = children
  return { ...paragraph(id), type: 'table', runs: [], metadata: { table } }
}

test('the embedded box reserves the default or bounded author height independently of the label font', () => {
  const block = embed()
  assert.equal(documentEmbeddedBlockHeight(block), 360)
  block.runs[0].fontSize = 72
  const model = modelWith([paragraph('before'), block, paragraph('after')]), layout = layoutDocument(model, measurer)
  const frame = documentEmbeddedLayoutFrames(model, layout, context)[0]
  assert.equal(frame.rectangle.height, 360)
  assert.equal(frame.rectangle.width, layout.pages[frame.page].content.width)
  assert.ok(layout.lines.find(line => line.target.blockId === 'after').y >= frame.rectangle.y + frame.rectangle.height)
  for (const height of [96, 128.5, 2048]) assert.equal(documentEmbeddedBlockHeight(embed('custom', height)), height)
  for (const height of [95, 2049, Number.NaN, Number.POSITIVE_INFINITY, '140']) assert.equal(documentEmbeddedBlockHeight(embed('invalid', height)), 360)
  assert.equal(documentEmbeddedBlockHeight(block, 180), 180)
})

test('hard breaks and long labels retain one complete source range and one flow box', () => {
  const label = '第一行\n第二行😀\r\n第三行' + '超长'.repeat(100), block = embed('hard', 180, label)
  const model = modelWith([block, paragraph('after')]), layout = layoutDocument(model, measurer)
  const lines = layout.lines.filter(line => line.target.blockId === block.id)
  assert.equal(lines.length, 1)
  assert.equal(lines[0].embedded, true)
  assert.equal(lines[0].start, 0)
  assert.equal(lines[0].end, label.length)
  assert.equal(lines[0].height, 180)
  assert.ok(lines[0].glyphs.some(glyph => glyph.offset >= label.indexOf('第三行')))
  assert.equal(documentEmbeddedLayoutFrames(model, layout, context).length, 1)
  assert.equal(runText(block.runs), label)
})

test('the body box moves intact to the next page rather than splitting the child viewport', () => {
  const before = paragraph('before'); before.style = { ...before.style, spacingRule: 'exact', lineHeight: 240 }
  const model = modelWith([before, embed('next', 360), paragraph('after')]), layout = layoutDocument(model, measurer)
  const frames = documentEmbeddedLayoutFrames(model, layout, context)
  assert.equal(frames.length, 1)
  assert.equal(frames[0].page, 1)
  assert.equal(frames[0].rectangle.height, 360)
  assert.equal(layout.lines.filter(line => line.embedded).length, 1)
  assert.ok(frames[0].rectangle.y + 360 <= layout.pages[1].content.y + layout.pages[1].content.height)
})

test('nested table content publishes the real cell block identity, usable width and cell clip', () => {
  const block = embed('cell-embed', 140), inner = tableBlock('inner', [block, paragraph('cell-tail')])
  const model = modelWith([tableBlock('outer', [inner])]), layout = layoutDocument(model, measurer)
  const frames = documentEmbeddedLayoutFrames(model, layout, context)
  assert.equal(frames.length, 1)
  assert.equal(frames[0].blockId, block.id)
  assert.equal(frames[0].rectangle.height, 140)
  const line = layout.lines.find(line => line.embedded)
  assert.equal(line.target.cellBlockId, block.id)
  assert.ok(frames[0].rectangle.width < layout.pages[0].content.width)
  assert.ok(line.clip)
  assert.ok(frames[0].clip.x >= line.clip.x && frames[0].clip.x + frames[0].clip.width <= line.clip.x + line.clip.width)
})

test('a nested embedding moves intact across a page boundary rather than splitting the child editor', () => {
  const before = paragraph('before'); before.style = { ...before.style, spacingRule: 'exact', lineHeight: 300 }
  const block = embed('paged-cell', 300, 'Cell\nsecond line'), model = modelWith([before, tableBlock('table', [block]), paragraph('tail')])
  const layout = layoutDocument(model, measurer), [frame] = documentEmbeddedLayoutFrames(model, layout, context)
  assert.equal(frame.page, 1); assert.equal(frame.rectangle.height, 300)
  const lines = layout.lines.filter(line => line.embedded)
  assert.equal(lines.length, 1); assert.equal(lines[0].end, runText(block.runs).length)
  assert.ok(frame.clip.height >= frame.rectangle.height)
})

test('physical frame identities survive movement but remain distinct for repeated flow columns', () => {
  const model = modelWith([embed('stable', 140)]), layout = layoutDocument(model, measurer), line = layout.lines[0]
  const [before] = documentEmbeddedLayoutFrames(model, layout, context)
  line.x += 20; line.y += 50
  const [after] = documentEmbeddedLayoutFrames(model, layout, context)
  assert.equal(after.key, before.key); assert.notDeepEqual(after.rectangle, before.rectangle)
  layout.lines.push({ ...line, x: line.x + 10, column: 1 })
  const repeated = documentEmbeddedLayoutFrames(model, layout, context)
  assert.equal(repeated.length, 2); assert.notEqual(repeated[0].key, repeated[1].key)
})

test('repeated headers have separate physical frames while retaining one stored embedding identity', () => {
  const model = modelWith([paragraph('body'), { ...paragraph('break'), type: 'pageBreak', runs: [] }, paragraph('body-2')])
  model.page.marginTop = 200
  const projection = projectDocumentStoryBlocks({ blocks: [embed('header-embed', 120)], runs: [], paragraphs: [], metadata: {} })
  model.sectionHeaderFooters = { first: { ...EMPTY_SECTION_HEADER_FOOTER, header: projection.text, storyContent: { header: projection.content } } }
  const layout = layoutDocument(model, measurer), frames = documentEmbeddedLayoutFrames(model, layout, context)
  assert.equal(frames.length, 2)
  assert.deepEqual(frames.map(frame => frame.page), [0, 1])
  assert.notEqual(frames[0].key, frames[1].key)
  assert.deepEqual(frames[0].host, { kind: 'story', sectionId: 'first', story: 'header' })
  assert.equal(frames[0].anchor.embeddingId, frames[1].anchor.embeddingId)
  assert.ok(frames.every(frame => frame.clip.height > 0 && frame.clip.height <= frame.rectangle.height))
})

test('a linked header checks the displayed section permissions instead of only its stored source section', () => {
  const model = modelWith([paragraph('body'), { ...paragraph('second'), type: 'sectionBreak', runs: [] }, paragraph('body-2')])
  model.page.marginTop = 200
  const projection = projectDocumentStoryBlocks({ blocks: [embed('header-embed', 120)], runs: [], paragraphs: [], metadata: {} })
  model.sectionHeaderFooters = {
    first: { ...EMPTY_SECTION_HEADER_FOOTER, header: projection.text, storyContent: { header: projection.content } },
    second: { ...EMPTY_SECTION_HEADER_FOOTER, linkToPrevious: true },
  }
  const layout = layoutDocument(model, measurer)
  assert.equal(documentEmbeddedLayoutFrames(model, layout, context).length, 2)
  model.permissionRules = [{ id: 'deny-linked-header', scope: 'entity', targetId: 'second:header', action: 'view', effect: 'deny', userIds: ['editor'] }]
  assert.deepEqual(documentEmbeddedLayoutFrames(model, layout, context).map(frame => frame.host.sectionId), ['first'])
})

test('paragraph, enclosing table, story and document view denials exclude the child without replacing the source content', () => {
  const model = modelWith([tableBlock('table', [embed('restricted', 140)])]), layout = layoutDocument(model, measurer)
  for (const [scope, targetId] of [['paragraph', 'restricted'], ['entity', 'table'], ['document', undefined]]) {
    model.permissionRules = [{ id: 'deny', scope, ...(targetId ? { targetId } : {}), action: 'view', effect: 'deny', userIds: ['editor'] }]
    assert.equal(documentEmbeddedLayoutFrames(model, layout, context).length, 0)
    assert.ok(findDocumentBlock(model, 'restricted').metadata[OFFICE_EMBEDDED_DOC_BLOCK])
  }
  model.permissionRules = [{ id: 'deny-edit', scope: 'paragraph', targetId: 'restricted', action: 'edit', effect: 'deny', userIds: ['editor'] }]
  assert.equal(documentEmbeddedLayoutFrames(model, layout, context).length, 1)
})

test('duplicate published lines do not create a second child session and missing pages or fully clipped boxes are omitted', () => {
  const model = modelWith([embed('duplicate', 140)]), layout = layoutDocument(model, measurer), line = layout.lines[0]
  layout.lines.push({ ...line })
  assert.equal(documentEmbeddedLayoutFrames(model, layout).length, 1)
  line.clip = { x: line.x, y: line.y + line.height + 1, width: line.width, height: 10 }
  layout.lines = [line]
  assert.equal(documentEmbeddedLayoutFrames(model, layout).length, 0)
  line.clip = undefined; line.page = 200
  assert.equal(documentEmbeddedLayoutFrames(model, layout).length, 0)
})

test('invalid embedding versions or missing identities remain ordinary text layout', () => {
  for (const anchor of [{ version: 2, embeddingId: 'a', childId: 'b' }, { version: 1, embeddingId: 'a' },
    { version: 1, embeddingId: ' ', childId: 'b' }]) {
    const block = embed('invalid'); block.metadata[OFFICE_EMBEDDED_DOC_BLOCK] = anchor
    const model = modelWith([block]), layout = layoutDocument(model, measurer)
    assert.equal(documentEmbeddedBlockHeight(block), undefined)
    assert.equal(layout.lines.some(line => line.embedded), false)
    assert.equal(documentEmbeddedLayoutFrames(model, layout).length, 0)
  }
})

test('zoom and viewport clipping preserve the whole child size and adjust only its screen offset', () => {
  const frame = { key: 'frame', blockId: 'embed', anchor: { version: 1, embeddingId: 'a', childId: 'b' },
    page: 0, rectangle: { x: 100, y: 200, width: 400, height: 360 }, clip: { x: 120, y: 220, width: 350, height: 300 } }
  const [entry] = documentEmbeddedViewportFrames([frame], { width: 420, height: 280, zoom: 125 }, { x: -100, y: -200 })
  assert.deepEqual(entry.clip, { x: 50, y: 75, width: 370, height: 205 })
  assert.deepEqual(entry.content, { x: -25, y: -25, width: 400, height: 360 })
  assert.equal(entry.scale, 1.25)
  assert.equal(documentEmbeddedViewportFrames([frame], { width: 420, height: 280, zoom: 100 }, { x: -1000, y: -1000 }).length, 0)
  assert.equal(documentEmbeddedViewportFrames([frame], { width: 0, height: 280, zoom: 100 }, { x: 0, y: 0 }).length, 0)
})

test('author insertion into a table cell retains parent history and the full embedding metadata after save and reopen', () => {
  const model = modelWith([tableBlock('table', [paragraph('cell', 'LeftRight')])]), studio = new OfficeStudio({ document: model, currentUserId: 'editor' })
  try {
    const point = { ...textTargets(studio.getDocumentModel(model.id)).find(target => target.cellBlockId === 'cell'), offset: 4 }
    const anchor = embed().metadata[OFFICE_EMBEDDED_DOC_BLOCK]
    const result = studio.executeDocumentEditorCommand(model.id, { id: 'doc.command.insert-embedded-unit', blockId: 'author', anchor }, collapsedSelection(point))
    assert.equal(result.changed, true)
    assert.equal(findDocumentBlock(studio.getDocumentModel(model.id), 'author').metadata[OFFICE_EMBEDDED_DOC_BLOCK].embeddingId, anchor.embeddingId)
    assert.equal(studio.undo('document', model.id), true)
    assert.equal(findDocumentBlock(studio.getDocumentModel(model.id), 'author'), undefined)
    assert.equal(studio.redo('document', model.id), true)
    const saved = new FDocument(studio, model.id).save(), reopened = new OfficeStudio({ document: saved, currentUserId: 'editor' })
    try { assert.deepEqual(findDocumentBlock(reopened.getDocumentModel(model.id), 'author').metadata[OFFICE_EMBEDDED_DOC_BLOCK], anchor) }
    finally { reopened.dispose() }
  } finally { studio.dispose() }
})

test('the auxiliary insertion command changes only its host and is reversible in the parent document history', () => {
  const model = modelWith([paragraph('body', 'Parent')]), host = { kind: 'story', sectionId: 'first', story: 'header' }
  const projection = projectDocumentStoryBlocks({ blocks: [paragraph('header', 'Header')], runs: [], paragraphs: [], metadata: {} })
  model.sectionHeaderFooters = { first: { ...EMPTY_SECTION_HEADER_FOOTER, header: projection.text, storyContent: { header: projection.content } } }
  const studio = new OfficeStudio({ document: model, currentUserId: 'editor' })
  try {
    const source = documentModelForBlockHost(studio.getDocumentModel(model.id), host), point = { ...textTargets(source)[0], offset: 3 }
    assert.equal(studio.executeDocumentEditorCommand(model.id, { id: 'doc.command.insert-embedded-unit', blockId: 'header-author',
      anchor: embed().metadata[OFFICE_EMBEDDED_DOC_BLOCK], host }, collapsedSelection(point)).changed, true)
    assert.equal(runText(studio.getDocumentModel(model.id).blocks[0].runs), 'Parent')
    assert.ok(findDocumentBlock(documentModelForBlockHost(studio.getDocumentModel(model.id), host), 'header-author'))
    assert.equal(studio.undo('document', model.id), true)
    assert.equal(findDocumentBlock(documentModelForBlockHost(studio.getDocumentModel(model.id), host), 'header-author'), undefined)
    assert.equal(studio.redo('document', model.id), true)
  } finally { studio.dispose() }
})

function authoredEmbedDocument(blocks = [paragraph('before', 'Left'), embed('object', 140, '\uFFFC'), paragraph('after', 'Right')]) {
  const model = modelWith(blocks)
  const object = findDocumentBlock(model, 'object'), source = { unitType: 2,
    ref: { file: { kind: 'uri', uri: 'fixture://source.xlsx' }, unit: { selector: 'child-book', type: 'sheet' } } }
  object.metadata[OFFICE_EMBEDDED_DOC_BLOCK].source = source
  object.metadata[OFFICE_EMBEDDED_DOC_BLOCK].interaction = 'interactive'
  writeOfficeEmbedResource(model, { version: 1, embeds: { 'object-relation': {
    embedId: 'object-relation', hostUnitId: model.id, hostType: 1, hostAnchorId: 'object',
    entry: FEmbedHostSurface.DocBlock, source, childType: 2, lifecycle: 'active', mode: 'interactive',
    childUnitId: 'runtime-only-child', createdAt: 1, updatedAt: 2,
  } } })
  return model
}
function clipboardBlocks(model, selection) {
  const data = documentSelectionClipboardData(model, selection)
  const encoded = /data-office-document-content="([^"]+)"/.exec(data.html)[1]
  const decoded = encoded.replace(/&(quot|#39|lt|gt|amp);/g, (_, name) => ({ quot: '"', '#39': "'", lt: '<', gt: '>', amp: '&' })[name])
  return readDocumentRichClipboardPayload(decoded)
}

test('deleting the embedded atom removes its carrier and relationship in the same reversible parent edit', () => {
  const model = authoredEmbedDocument(), studio = new OfficeStudio({ document: model, currentUserId: 'editor' })
  try {
    const original = cloneModel(readOfficeEmbedResource(studio.getDocumentModel(model.id)).embeds['object-relation'])
    const selected = collapsedSelection({ blockId: 'object', offset: 1 })
    assert.equal(studio.executeDocumentEditorCommand(model.id, { id: 'doc.command.delete', direction: -1 }, selected).changed, true)
    let current = studio.getDocumentModel(model.id)
    assert.equal(findDocumentBlock(current, 'object').metadata[OFFICE_EMBEDDED_DOC_BLOCK], undefined)
    assert.equal(readOfficeEmbedResource(current).embeds['object-relation'].lifecycle, 'soft-deleted')
    assert.deepEqual(readOfficeEmbedResource(current).embeds['object-relation'].source, original.source)
    assert.equal(studio.undo('document', model.id), true)
    assert.ok(findDocumentBlock(studio.getDocumentModel(model.id), 'object').metadata[OFFICE_EMBEDDED_DOC_BLOCK])
    assert.deepEqual(readOfficeEmbedResource(studio.getDocumentModel(model.id)).embeds['object-relation'], original)
    assert.equal(studio.redo('document', model.id), true)
    const saved = new FDocument(studio, model.id).save(), reopened = new OfficeStudio({ document: saved, currentUserId: 'editor' })
    try {
      current = reopened.getDocumentModel(model.id)
      assert.equal(findDocumentBlock(current, 'object').metadata[OFFICE_EMBEDDED_DOC_BLOCK], undefined)
      assert.equal(readOfficeEmbedResource(current).embeds['object-relation'].lifecycle, 'soft-deleted')
    } finally { reopened.dispose() }
  } finally { studio.dispose() }
})

test('a legacy caption is deleted atomically and adjoining deletion preserves the surrounding text', () => {
  for (const location of ['caption', 'before', 'after']) {
    const model = authoredEmbedDocument([paragraph('before', 'Left'), embed('object', 140, 'Legacy embedded sheet'), paragraph('after', 'Right')])
    const studio = new OfficeStudio({ document: model, currentUserId: 'editor' })
    try {
      const point = location === 'caption' ? { blockId: 'object', offset: 3 } : location === 'before'
        ? { blockId: 'before', offset: 4 } : { blockId: 'after', offset: 0 }
      studio.executeDocumentEditorCommand(model.id, { id: 'doc.command.delete', direction: location === 'before' ? 1 : -1 }, collapsedSelection(point))
      const current = studio.getDocumentModel(model.id)
      assert.equal(findDocumentBlock(current, 'object')?.metadata[OFFICE_EMBEDDED_DOC_BLOCK], undefined)
      assert.equal(findDocumentBlock(current, 'object') && runText(findDocumentBlock(current, 'object').runs), location === 'caption' ? '' : undefined)
      assert.equal(runText(findDocumentBlock(current, 'before').runs), 'Left')
      assert.equal(runText(findDocumentBlock(current, 'after').runs), 'Right')
      assert.equal(readOfficeEmbedResource(current).embeds['object-relation'].lifecycle, 'soft-deleted')
    } finally { studio.dispose() }
  }
})

test('typing and block insertion at an embed boundary keep its current source and carrier intact', () => {
  for (const offset of [0, 1]) {
    const model = authoredEmbedDocument(), studio = new OfficeStudio({ document: model, currentUserId: 'editor' })
    try {
      const original = cloneModel(findDocumentBlock(studio.getDocumentModel(model.id), 'object'))
      studio.executeDocumentEditorCommand(model.id, { id: 'doc.command.insert-text', text: 'Typed' }, collapsedSelection({ blockId: 'object', offset }))
      let current = studio.getDocumentModel(model.id), index = current.blocks.findIndex(block => block.id === 'object')
      assert.deepEqual(findDocumentBlock(current, 'object'), original)
      assert.equal(runText(current.blocks[index + (offset === 0 ? -1 : 1)].runs), 'Typed')
      studio.executeDocumentEditorCommand(model.id, { id: 'doc.command.paste-blocks', blocks: [paragraph('incoming', 'First'), paragraph('next', 'Second')] },
        collapsedSelection({ blockId: 'object', offset }))
      current = studio.getDocumentModel(model.id)
      assert.deepEqual(findDocumentBlock(current, 'object'), original)
      assert.equal(readOfficeEmbedResource(current).embeds['object-relation'].lifecycle, 'active')
    } finally { studio.dispose() }
  }
})

test('copying an embedded caption publishes a fresh relationship to the same source with parent undo and redo', () => {
  const model = authoredEmbedDocument(), studio = new OfficeStudio({ document: model, currentUserId: 'editor' })
  try {
    const source = studio.getDocumentModel(model.id)
    const copies = clipboardBlocks(source, { anchor: { blockId: 'object', offset: 0 }, focus: { blockId: 'object', offset: 1 } })
    const original = cloneModel(source)
    assert.equal(studio.executeDocumentEditorCommand(model.id, { id: 'doc.command.paste-blocks', blocks: copies }, collapsedSelection({ blockId: 'after', offset: 5 })).changed, true)
    let current = studio.getDocumentModel(model.id)
    const block = current.blocks.find(block => block.metadata[OFFICE_EMBEDDED_DOC_BLOCK] && block.id !== 'object')
    assert.ok(block)
    const anchor = block.metadata[OFFICE_EMBEDDED_DOC_BLOCK], descriptor = readOfficeEmbedResource(current).embeds[anchor.embeddingId]
    assert.notEqual(anchor.embeddingId, 'object-relation')
    assert.equal(descriptor.hostAnchorId, block.id)
    assert.deepEqual(descriptor.source, readOfficeEmbedResource(original).embeds['object-relation'].source)
    assert.equal(descriptor.childUnitId, undefined)
    assert.equal(descriptor.createdAt, undefined)
    assert.equal(block.metadata.documentClipboardEmbed, undefined)
    assert.equal(studio.undo('document', model.id), true)
    assert.deepEqual(readOfficeEmbedResource(studio.getDocumentModel(model.id)), readOfficeEmbedResource(original))
    assert.equal(studio.redo('document', model.id), true)
    current = studio.getDocumentModel(model.id)
    assert.equal(findDocumentBlock(current, block.id).metadata[OFFICE_EMBEDDED_DOC_BLOCK].embeddingId, anchor.embeddingId)
    const saved = new FDocument(studio, model.id).save(), reopened = new OfficeStudio({ document: saved, currentUserId: 'editor' })
    try { assert.deepEqual(readOfficeEmbedResource(reopened.getDocumentModel(model.id)).embeds[anchor.embeddingId].source, descriptor.source) }
    finally { reopened.dispose() }
  } finally { studio.dispose() }
})

test('a copied embed pasted into another document owns the new host and descriptor without mutating the source', () => {
  const source = authoredEmbedDocument(), before = cloneModel(source)
  const copies = clipboardBlocks(source, { anchor: { blockId: 'object', offset: 0 }, focus: { blockId: 'object', offset: 1 } })
  const destination = { ...modelWith([paragraph('destination', 'Paste here')]), id: 'destination-document' }
  const studio = new OfficeStudio({ document: destination, currentUserId: 'editor' })
  try {
    studio.executeDocumentEditorCommand(destination.id, { id: 'doc.command.paste-blocks', blocks: copies }, collapsedSelection({ blockId: 'destination', offset: 0 }))
    const current = studio.getDocumentModel(destination.id), block = current.blocks.find(block => block.metadata[OFFICE_EMBEDDED_DOC_BLOCK])
    const anchor = block.metadata[OFFICE_EMBEDDED_DOC_BLOCK], descriptor = readOfficeEmbedResource(current).embeds[anchor.embeddingId]
    assert.equal(anchor.parentUnitId, destination.id)
    assert.equal(descriptor.hostUnitId, destination.id)
    assert.equal(descriptor.hostAnchorId, block.id)
    assert.deepEqual(descriptor.source, readOfficeEmbedResource(source).embeds['object-relation'].source)
    assert.deepEqual(source, before)
  } finally { studio.dispose() }
})

test('clearing an embedded table cell soft-deletes its relationship and undo restores the same source', () => {
  const model = authoredEmbedDocument([tableBlock('table', [embed('object', 140, '\uFFFC')]), paragraph('after', 'Right')])
  const studio = new OfficeStudio({ document: model, currentUserId: 'editor' })
  try {
    const point = { ...textTargets(studio.getDocumentModel(model.id)).find(target => target.cellBlockId === 'object'), offset: 0 }
    const original = cloneModel(readOfficeEmbedResource(studio.getDocumentModel(model.id)))
    studio.executeDocumentEditorCommand(model.id, { id: 'doc.command.table-set-range-text', tableId: 'table',
      range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }, mode: 'clear' }, collapsedSelection(point))
    const current = studio.getDocumentModel(model.id)
    assert.equal(findDocumentBlock(current, 'object')?.metadata[OFFICE_EMBEDDED_DOC_BLOCK], undefined)
    assert.equal(readOfficeEmbedResource(current).embeds['object-relation'].lifecycle, 'soft-deleted')
    assert.equal(studio.undo('document', model.id), true)
    assert.deepEqual(readOfficeEmbedResource(studio.getDocumentModel(model.id)), original)
    assert.ok(findDocumentBlock(studio.getDocumentModel(model.id), 'object').metadata[OFFICE_EMBEDDED_DOC_BLOCK])
  } finally { studio.dispose() }
})

test('copying into an auxiliary host publishes the descriptor with that host and undo restores both', () => {
  const model = authoredEmbedDocument(), host = { kind: 'story', sectionId: 'first', story: 'header' }
  const projection = projectDocumentStoryBlocks({ blocks: [paragraph('header', 'Header')], runs: [], paragraphs: [], metadata: {} })
  model.sectionHeaderFooters = { first: { ...EMPTY_SECTION_HEADER_FOOTER, header: projection.text, storyContent: { header: projection.content } } }
  const studio = new OfficeStudio({ document: model, currentUserId: 'editor' })
  try {
    const before = studio.getDocumentModel(model.id), original = cloneModel(readOfficeEmbedResource(before))
    const copies = clipboardBlocks(before, { anchor: { blockId: 'object', offset: 0 }, focus: { blockId: 'object', offset: 1 } })
    studio.executeDocumentEditorCommand(model.id, { id: 'doc.command.paste-blocks', blocks: copies, host }, collapsedSelection({ blockId: 'header', offset: 6 }))
    const current = studio.getDocumentModel(model.id), scoped = documentModelForBlockHost(current, host)
    const block = scoped.blocks.find(block => block.metadata[OFFICE_EMBEDDED_DOC_BLOCK])
    assert.ok(block)
    const anchor = block.metadata[OFFICE_EMBEDDED_DOC_BLOCK], descriptor = readOfficeEmbedResource(current).embeds[anchor.embeddingId]
    assert.equal(descriptor.hostAnchorId, block.id)
    assert.deepEqual(descriptor.source, original.embeds['object-relation'].source)
    assert.equal(readOfficeEmbedResource(current).embeds['object-relation'].lifecycle, 'active')
    assert.equal(studio.undo('document', model.id), true)
    assert.deepEqual(readOfficeEmbedResource(studio.getDocumentModel(model.id)), original)
    assert.equal(documentModelForBlockHost(studio.getDocumentModel(model.id), host).blocks.some(block => block.metadata[OFFICE_EMBEDDED_DOC_BLOCK]), false)
  } finally { studio.dispose() }
})

test('a denied adjoining delete cannot remove an embed through an editable neighbouring paragraph', () => {
  const model = authoredEmbedDocument()
  model.permissionRules = [{ id: 'locked-object', scope: 'paragraph', targetId: 'object', action: 'edit', effect: 'deny', userIds: ['editor'] }]
  const studio = new OfficeStudio({ document: model, currentUserId: 'editor' })
  try {
    const before = cloneModel(studio.getDocumentModel(model.id))
    assert.throws(() => studio.executeDocumentEditorCommand(model.id, { id: 'doc.command.delete', direction: -1 }, collapsedSelection({ blockId: 'after', offset: 0 })))
    assert.deepEqual(studio.getDocumentModel(model.id), before)
    assert.equal(studio.undo('document', model.id), false)
  } finally { studio.dispose() }
})

test('replacing a reopened embedded object with equal text removes its relationship and native custom block', () => {
  const initial = new OfficeStudio({ document: authoredEmbedDocument(), currentUserId: 'editor' })
  let saved
  try { saved = new FDocument(initial, 'embedded-layout').save() } finally { initial.dispose() }
  const studio = new OfficeStudio({ document: saved, currentUserId: 'editor' })
  try {
    assert.ok(findDocumentBlock(studio.getDocumentModel('embedded-layout'), 'object').metadata.univerBodyCustomBlock)
    studio.executeDocumentEditorCommand('embedded-layout', { id: 'doc.command.insert-text', text: '\uFFFC' },
      { anchor: { blockId: 'object', offset: 0 }, focus: { blockId: 'object', offset: 1 } })
    const current = studio.getDocumentModel('embedded-layout')
    assert.equal(runText(findDocumentBlock(current, 'object').runs), '\uFFFC')
    assert.equal(findDocumentBlock(current, 'object').metadata[OFFICE_EMBEDDED_DOC_BLOCK], undefined)
    assert.equal(readOfficeEmbedResource(current).embeds['object-relation'].lifecycle, 'soft-deleted')
    const reopened = new OfficeStudio({ document: new FDocument(studio, 'embedded-layout').save(), currentUserId: 'editor' })
    try {
      const block = findDocumentBlock(reopened.getDocumentModel('embedded-layout'), 'object')
      assert.equal(runText(block.runs), '\uFFFC')
      assert.equal(block.metadata[OFFICE_EMBEDDED_DOC_BLOCK], undefined)
      assert.equal(block.metadata.univerBodyCustomBlock, undefined)
    } finally { reopened.dispose() }
  } finally { studio.dispose() }
})

test('half-open selections at an embedded boundary preserve the neighbouring unselected carrier', () => {
  for (const side of ['before', 'after']) for (const reverse of [false, true]) {
    const model = authoredEmbedDocument(), studio = new OfficeStudio({ document: model, currentUserId: 'editor' })
    try {
      const original = cloneModel(findDocumentBlock(studio.getDocumentModel(model.id), 'object'))
      const start = side === 'before' ? { blockId: 'before', offset: 0 } : { blockId: 'object', offset: 1 }
      const end = side === 'before' ? { blockId: 'object', offset: 0 } : { blockId: 'after', offset: 5 }
      const selection = reverse ? { anchor: end, focus: start } : { anchor: start, focus: end }
      const copied = clipboardBlocks(studio.getDocumentModel(model.id), selection)
      assert.ok(copied.every(block => !block.metadata[OFFICE_EMBEDDED_DOC_BLOCK]))
      studio.executeDocumentEditorCommand(model.id, { id: 'doc.command.delete', direction: -1 }, selection)
      const current = studio.getDocumentModel(model.id)
      assert.deepEqual(findDocumentBlock(current, 'object'), original)
      assert.equal(readOfficeEmbedResource(current).embeds['object-relation'].lifecycle, 'active')
      assert.equal(runText(findDocumentBlock(current, side).runs), '')
    } finally { studio.dispose() }
  }
})

test('a table clipboard copy rebinds a nested embedded carrier and publishes only its new relationship', () => {
  const model = authoredEmbedDocument([tableBlock('table', [embed('object', 140, '\uFFFC')]), paragraph('after', 'Right')])
  const studio = new OfficeStudio({ document: model, currentUserId: 'editor' })
  try {
    const source = studio.getDocumentModel(model.id)
    const selection = createDocumentTableViewSelection(source, 'table', { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }, 'table')
    const copies = clipboardBlocks(source, selection)
    studio.executeDocumentEditorCommand(model.id, { id: 'doc.command.paste-blocks', blocks: copies }, collapsedSelection({ blockId: 'after', offset: 5 }))
    const current = studio.getDocumentModel(model.id)
    const descriptors = Object.values(readOfficeEmbedResource(current).embeds)
    assert.equal(descriptors.length, 2)
    const copied = descriptors.find(descriptor => descriptor.embedId !== 'object-relation')
    assert.notEqual(copied.hostAnchorId, 'object')
    assert.equal(findDocumentBlock(current, copied.hostAnchorId).metadata[OFFICE_EMBEDDED_DOC_BLOCK].embeddingId, copied.embedId)
    assert.deepEqual(copied.source, descriptors.find(descriptor => descriptor.embedId === 'object-relation').source)
  } finally { studio.dispose() }
})

test('copied footnote and endnote content publishes its embed and deleting the note preserves the original source', () => {
  for (const kind of ['footnote', 'endnote']) {
    const model = authoredEmbedDocument()
    const content = projectDocumentStoryBlocks({ blocks: [cloneModel(findDocumentBlock(model, 'object'))], runs: [], paragraphs: [], metadata: {} }).content
    const inserted = insertDocumentNote(model, collapsedSelection({ blockId: 'after', offset: 5 }), kind, { noteId: 'copied-note', content })
    const scoped = documentModelForBlockHost(model, inserted.host), block = scoped.blocks.find(block => block.metadata[OFFICE_EMBEDDED_DOC_BLOCK])
    const anchor = block.metadata[OFFICE_EMBEDDED_DOC_BLOCK], resource = readOfficeEmbedResource(model)
    assert.notEqual(anchor.embeddingId, 'object-relation')
    assert.equal(resource.embeds[anchor.embeddingId].hostAnchorId, block.id)
    assert.deepEqual(resource.embeds[anchor.embeddingId].source, resource.embeds['object-relation'].source)
    assert.equal(deleteDocumentNote(model, kind, 'copied-note'), true)
    assert.equal(readOfficeEmbedResource(model).embeds[anchor.embeddingId].lifecycle, 'soft-deleted')
    assert.equal(readOfficeEmbedResource(model).embeds['object-relation'].lifecycle, 'active')
  }
})

test('replacing a note decoration retires the copied embed while keeping its source relationship intact', () => {
  const model = authoredEmbedDocument()
  const separator = projectDocumentStoryBlocks({ blocks: [cloneModel(findDocumentBlock(model, 'object'))], runs: [], paragraphs: [], metadata: {} }).content
  assert.equal(setDocumentNoteSettings(model, 'footnote', { separator }), true)
  const scoped = documentModelForBlockHost(model, { kind: 'noteDecoration', noteKind: 'footnote', decoration: 'separator' })
  const block = scoped.blocks.find(block => block.metadata[OFFICE_EMBEDDED_DOC_BLOCK]), anchor = block.metadata[OFFICE_EMBEDDED_DOC_BLOCK]
  assert.notEqual(anchor.embeddingId, 'object-relation')
  assert.equal(readOfficeEmbedResource(model).embeds[anchor.embeddingId].hostAnchorId, block.id)
  assert.equal(setDocumentNoteSettings(model, 'footnote', null), true)
  assert.equal(readOfficeEmbedResource(model).embeds[anchor.embeddingId].lifecycle, 'soft-deleted')
  assert.equal(readOfficeEmbedResource(model).embeds['object-relation'].lifecycle, 'active')
})

test('the independent range facade uses the same atomic deletion and half-open embed boundaries', () => {
  const model = authoredEmbedDocument(), original = cloneModel(model)
  for (const [start, end, replacement, retained] of [[5, 6, '', false], [5, 6, '\uFFFC', false], [0, 5, '', true], [6, 12, '', true]]) {
    const updated = replaceDocumentRange(model, start, end, replacement)
    assert.equal(!!findDocumentBlock(updated, 'object').metadata[OFFICE_EMBEDDED_DOC_BLOCK], retained)
    assert.equal(readOfficeEmbedResource(updated).embeds['object-relation'].lifecycle, retained ? 'active' : 'soft-deleted')
    if (retained) assert.deepEqual(findDocumentBlock(updated, 'object'), findDocumentBlock(original, 'object'))
    else assert.equal(runText(findDocumentBlock(updated, 'object').runs), replacement)
    assert.deepEqual(readOfficeEmbedResource(updated).embeds['object-relation'].source, readOfficeEmbedResource(original).embeds['object-relation'].source)
  }
  assert.deepEqual(model, original)
  const legacy = authoredEmbedDocument([paragraph('before', 'Left'), embed('object', 140, 'Legacy caption'), paragraph('after', 'Right')])
  const replaced = replaceDocumentRange(legacy, 7, 8, 'X')
  assert.equal(runText(findDocumentBlock(replaced, 'object').runs), 'X')
  assert.equal(findDocumentBlock(replaced, 'object').metadata[OFFICE_EMBEDDED_DOC_BLOCK], undefined)
})

test('the range facade inserts text beside an embedded carrier without splitting its caption', () => {
  for (const offset of [5, 6]) {
    const model = authoredEmbedDocument(), original = cloneModel(findDocumentBlock(model, 'object'))
    const updated = replaceDocumentRange(model, offset, offset, 'New\nparagraph')
    const index = updated.blocks.findIndex(block => block.id === 'object')
    const inserted = offset === 5 ? updated.blocks.slice(index - 2, index) : updated.blocks.slice(index + 1, index + 3)
    assert.deepEqual(inserted.map(block => runText(block.runs)), ['New', 'paragraph'])
    assert.deepEqual(findDocumentBlock(updated, 'object'), original)
    assert.equal(readOfficeEmbedResource(updated).embeds['object-relation'].lifecycle, 'active')
  }
})

test('inserting a note at either edge of an embed creates a neighbouring reference paragraph', () => {
  for (const offset of [0, 1]) {
    const model = authoredEmbedDocument(), original = cloneModel(findDocumentBlock(model, 'object'))
    const inserted = insertDocumentNote(model, collapsedSelection({ blockId: 'object', offset }), 'footnote', { text: 'Note' })
    const index = model.blocks.findIndex(block => block.id === 'object')
    assert.deepEqual(findDocumentBlock(model, 'object'), original)
    assert.equal(inserted.note.referenceBlockId, model.blocks[index + (offset === 0 ? -1 : 1)].id)
    assert.equal(readOfficeEmbedResource(model).embeds['object-relation'].lifecycle, 'active')
  }
})

test('the direct table text planner replaces equal caption text and retires its embedded relationship', () => {
  const model = authoredEmbedDocument([tableBlock('table', [embed('object', 140, '\uFFFC')]), paragraph('after', 'Right')])
  const point = { ...textTargets(model).find(target => target.cellBlockId === 'object'), offset: 0 }
  const command = { id: 'doc.command.table-set-cell-text', tableId: 'table', row: 0, column: 0, text: '\uFFFC' }
  const plan = prepareDocumentTableMutation(model, collapsedSelection(point), command,
    { blockId: 'table', range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 } }, context)
  assert.equal(plan.changed, true)
  assert.equal(runText(findDocumentBlock(plan.model, 'object').runs), '\uFFFC')
  assert.equal(findDocumentBlock(plan.model, 'object').metadata[OFFICE_EMBEDDED_DOC_BLOCK], undefined)
  assert.equal(readOfficeEmbedResource(plan.model).embeds['object-relation'].lifecycle, 'soft-deleted')
  assert.ok(findDocumentBlock(model, 'object').metadata[OFFICE_EMBEDDED_DOC_BLOCK])
  assert.equal(readOfficeEmbedResource(model).embeds['object-relation'].lifecycle, 'active')
})

test('API paste checks the real source embed view and document copy permissions before publishing a carrier', () => {
  for (const location of ['paragraph', 'table', 'story', 'document-view', 'document-copy']) {
    const model = authoredEmbedDocument(location === 'table'
      ? [tableBlock('table', [embed('object', 140, '\uFFFC')]), paragraph('after', 'Right')] : undefined)
    let source = model, selection = { anchor: { blockId: 'object', offset: 0 }, focus: { blockId: 'object', offset: 1 } }
    if (location === 'story') {
      const object = findDocumentBlock(model, 'object')
      model.blocks.splice(model.blocks.indexOf(object), 1)
      const projection = projectDocumentStoryBlocks({ blocks: [object], runs: [], paragraphs: [], metadata: {} })
      model.sectionHeaderFooters = { first: { ...EMPTY_SECTION_HEADER_FOOTER,
        header: projection.text, storyContent: { header: projection.content } } }
      source = documentModelForBlockHost(model, { kind: 'story', sectionId: 'first', story: 'header' })
    } else if (location === 'table') {
      const target = textTargets(model).find(target => target.cellBlockId === 'object')
      selection = { anchor: { ...target, offset: 0 }, focus: { ...target, offset: 1 } }
    }
    const blocks = clipboardBlocks(source, selection)
    model.permissionRules = [{ id: 'denied-source', scope: location.startsWith('document') ? 'document' : location === 'paragraph' ? 'paragraph' : 'entity',
      ...(location.startsWith('document') ? {} : { targetId: location === 'paragraph' ? 'object' : location === 'table' ? 'table' : 'first:header' }),
      action: location === 'document-copy' ? 'copy' : 'view', effect: 'deny', userIds: ['editor'] }]
    const before = cloneModel(model)
    assert.throws(() => executeDocumentCommand(model, collapsedSelection({ blockId: 'after', offset: 5 }),
      { id: 'doc.command.paste-blocks', blocks }, context), /permission denied/)
    assert.deepEqual(model, before)
  }
})

test('the legacy header range replaces its real embedded block and retires the relationship in parent history', () => {
  const model = authoredEmbedDocument(), object = findDocumentBlock(model, 'object')
  model.blocks.splice(model.blocks.indexOf(object), 1)
  const projection = projectDocumentStoryBlocks({ blocks: [object, paragraph('header-tail', 'Tail')], runs: [], paragraphs: [], metadata: {} })
  model.sectionHeaderFooters = { first: { ...EMPTY_SECTION_HEADER_FOOTER,
    header: projection.text, storyContent: { header: projection.content } } }
  const studio = new OfficeStudio({ document: model, currentUserId: 'editor' })
  try {
    const current = studio.getDocumentModel(model.id), before = cloneModel(current)
    const patch = replaceStoryRange(resolveSectionHeaderFooter(current, 'first'), 'header', 0, 1, 'Replaced', current)
    const direct = cloneModel(current)
    applySectionHeaderFooter(direct, 'first', patch)
    assert.equal(readOfficeEmbedResource(direct).embeds['object-relation'].lifecycle, 'soft-deleted')
    assert.equal(resolveSectionHeaderFooter(direct, 'first').header, 'Replaced\nTail')
    assert.equal(studio.executeDocumentEditorCommand(model.id, { id: 'doc.command.set-section-header-footer', sectionId: 'first', patch },
      collapsedSelection({ blockId: 'after', offset: 0 })).changed, true)
    const updated = studio.getDocumentModel(model.id), header = resolveSectionHeaderFooter(updated, 'first')
    assert.equal(storyBuffer(header, 'header').value, 'Replaced\nTail')
    assert.equal(header.storyContent.header.blocks[0].metadata[OFFICE_EMBEDDED_DOC_BLOCK], undefined)
    assert.equal(readOfficeEmbedResource(updated).embeds['object-relation'].lifecycle, 'soft-deleted')
    assert.deepEqual(updated.blocks, before.blocks)
    assert.equal(studio.undo('document', model.id), true)
    assert.equal(readOfficeEmbedResource(studio.getDocumentModel(model.id)).embeds['object-relation'].lifecycle, 'active')
    assert.equal(studio.redo('document', model.id), true)
    assert.equal(resolveSectionHeaderFooter(studio.getDocumentModel(model.id), 'first').header, 'Replaced\nTail')
  } finally { studio.dispose() }
})

test('a plain header setter updates stored blocks instead of being overwritten by their old projection', () => {
  const model = modelWith([paragraph('body', 'Body')])
  const projection = projectDocumentStoryBlocks({ blocks: [paragraph('header', 'Old'), paragraph('tail', 'Tail')], runs: [], paragraphs: [], metadata: {} })
  model.sectionHeaderFooters = { first: { ...EMPTY_SECTION_HEADER_FOOTER,
    header: projection.text, storyContent: { header: projection.content } } }
  applySectionHeaderFooter(model, 'first', { header: 'New\nTail' })
  assert.equal(resolveSectionHeaderFooter(model, 'first').header, 'New\nTail')
  assert.equal(runText(model.sectionHeaderFooters.first.storyContent.header.blocks[0].runs), 'New')
  assert.equal(model.sectionHeaderFooters.first.storyContent.header.blocks[1].id, 'tail')
})

test('legacy block-story field edits keep half-open boundaries and remove zero-cache objects atomically', () => {
  for (const cache of ['7', '']) {
    const model = modelWith([paragraph('body', 'Body')]), header = paragraph('header', 'A' + cache + 'Tail')
    setDocumentTextFields(header, [{ id: 'page-author', field: 'PAGE', instruction: 'PAGE', cachedResult: cache,
      startOffset: 1, endOffset: 1 + cache.length }])
    const projection = projectDocumentStoryBlocks({ blocks: [header], runs: [], paragraphs: [], metadata: {} })
    model.sectionHeaderFooters = { first: { ...EMPTY_SECTION_HEADER_FOOTER,
      header: projection.text, storyContent: { header: projection.content }, pageFields: projection.pageFields } }
    let section = resolveSectionHeaderFooter(model, 'first')
    applySectionHeaderFooter(model, 'first', replaceStoryRange(section, 'header', 0, 1, 'Before', model))
    section = resolveSectionHeaderFooter(model, 'first')
    assert.equal(storyBuffer(section, 'header').value, 'Before\uFFFCTail')
    assert.equal(section.pageFields[0].cachedResult, cache)
    applySectionHeaderFooter(model, 'first', replaceStoryRange(section, 'header', 6, 7, '', model))
    section = resolveSectionHeaderFooter(model, 'first')
    assert.equal(storyBuffer(section, 'header').value, 'BeforeTail')
    assert.equal(section.pageFields.length, 0)
    assert.equal(documentTextFields(section.storyContent.header.blocks[0]).length, 0)
  }
})

test('a legacy field insertion becomes an editable native field in its real block tree', () => {
  const model = modelWith([paragraph('body', 'Body')]), projection = projectDocumentStoryBlocks({
    blocks: [paragraph('header', 'AB')], runs: [], paragraphs: [], metadata: {} })
  model.sectionHeaderFooters = { first: { ...EMPTY_SECTION_HEADER_FOOTER,
    header: projection.text, storyContent: { header: projection.content } } }
  const section = resolveSectionHeaderFooter(model, 'first')
  applySectionHeaderFooter(model, 'first', replaceStoryRange(section, 'header', 1, 1,
    { field: 'PAGE', instruction: 'PAGE', cachedResult: '12' }, model))
  const updated = resolveSectionHeaderFooter(model, 'first'), blocks = updated.storyContent.header.blocks
  assert.equal(storyBuffer(updated, 'header').value, 'A\uFFFCB')
  assert.equal(documentTextFieldParagraphs({ blocks })[0].text, 'A12B')
  assert.equal(documentTextFields(blocks[0])[0].cachedResult, '12')
  assert.deepEqual(model.blocks.map(block => runText(block.runs)), ['Body'])
})

function withBlockHeader(blocks) {
  const model = modelWith([paragraph('body', 'Body')]), projection = projectDocumentStoryBlocks({ blocks, runs: [], paragraphs: [], metadata: {} })
  model.sectionHeaderFooters = { first: { ...EMPTY_SECTION_HEADER_FOOTER, header: projection.text,
    storyContent: { header: projection.content }, pageFields: projection.pageFields } }
  return model
}

test('legacy header block plans replay with inline SDT and comment anchors and reject a stale source atomically', () => {
  const model = withBlockHeader([paragraph('header', 'abcdef')]), host = { kind: 'story', sectionId: 'first', story: 'header' }
  model.contentControls = [{ id: 'inline-control', type: 'richText', blockId: 'header', startOffset: 2, endOffset: 4, lock: 'unlocked' }]
  const scoped = documentModelForBlockHost(model, host), thread = createDocumentThreadComment(scoped,
    { anchor: { blockId: 'header', offset: 2 }, focus: { blockId: 'header', offset: 4 } }, 'Review', { ...context, displayName: 'Editor' })
  applyDocumentBlockHostModel(model, host, scoped)
  const patch = replaceStoryRange(resolveSectionHeaderFooter(model, 'first'), 'header', 0, 0, 'ZZ', model)
  applySectionHeaderFooter(model, 'first', patch)
  assert.equal(resolveSectionHeaderFooter(model, 'first').header, 'ZZabcdef')
  assert.deepEqual([model.contentControls[0].startOffset, model.contentControls[0].endOffset], [4, 6])
  assert.deepEqual(model.comments[thread.id].anchor, [{ blockId: 'header', startOffset: 4, endOffset: 6, text: 'cd' }])
  assert.equal(Object.hasOwn(model.sectionHeaderFooters.first, 'blockEdits'), false)
  const before = cloneModel(model)
  assert.throws(() => applySectionHeaderFooter(model, 'first', patch), /来源|变化/)
  assert.deepEqual(model, before)
  model.contentControls[0].lock = 'contentLocked'
  const locked = cloneModel(model), denied = replaceStoryRange(resolveSectionHeaderFooter(model, 'first'), 'header', 5, 5, 'X', model)
  assert.throws(() => applySectionHeaderFooter(model, 'first', denied))
  assert.deepEqual(model, locked)
  assert.deepEqual(model.blocks.map(block => runText(block.runs)), ['Body'])
})

test('a pageFields-only cache patch updates native single or cross-paragraph fields and migrates their SDT and comment suffix', () => {
  for (const cross of [false, true]) {
    const first = paragraph('field-first', cross ? 'A7' : 'A7B'), last = paragraph('field-last', '8B')
    const packet = { version: 1, begin: { blockId: first.id, offset: 1, noteReferenceCount: 0 }, hasSeparator: true,
      parts: [{ blockId: first.id, offset: 1, noteReferenceCount: 0, xml: '<w:instrText> PAGE </w:instrText>' }] }
    setDocumentTextFields(first, [{ id: 'native-page', field: 'PAGE', instruction: 'PAGE', startOffset: 1,
      endOffset: cross ? 1 : 2, ...(cross ? { endBlockId: last.id } : {}), cachedResult: cross ? '7\n8' : '7',
      metadata: { source: { sourceFormat: 'complex', instructionPacket: packet } } }])
    const model = withBlockHeader([first, ...(cross ? [last] : []), paragraph('untouched', 'Tail')])
    const suffixId = cross ? last.id : first.id, suffixStart = cross ? 1 : 2
    model.contentControls = [{ id: 'suffix-control', type: 'richText', blockId: suffixId,
      startOffset: suffixStart, endOffset: suffixStart + 1, lock: 'unlocked' }]
    const host = { kind: 'story', sectionId: 'first', story: 'header' }, scoped = documentModelForBlockHost(model, host)
    const thread = createDocumentThreadComment(scoped, { anchor: { blockId: suffixId, offset: suffixStart }, focus: { blockId: suffixId, offset: suffixStart + 1 } },
      'Suffix', { ...context, displayName: 'Editor' })
    applyDocumentBlockHostModel(model, host, scoped)
    const section = resolveSectionHeaderFooter(model, 'first')
    applySectionHeaderFooter(model, 'first', { pageFields: section.pageFields.map(field => ({ ...field, cachedResult: '123\n456' })) })
    const updated = resolveSectionHeaderFooter(model, 'first'), current = documentModelForBlockHost(model, host)
    const range = documentTextFieldRanges(current).find(range => range.field.id === 'native-page')
    assert.equal(updated.header, 'AB\nTail')
    assert.equal(storyBuffer(updated, 'header').value, 'A\uFFFCB\nTail')
    assert.equal(range.field.cachedResult, '123\n456')
    assert.notEqual(range.endParagraph.block.id, range.startParagraph.block.id)
    assert.equal(range.field.endBlockId, range.endParagraph.block.id)
    assert.equal(range.field.endOffset, 3)
    assert.equal(range.field.metadata.source.instructionPacket.begin.blockId, first.id)
    assert.equal(range.field.metadata.source.instructionPacket.parts[0].xml, packet.parts[0].xml)
    const control = model.contentControls.find(control => control.id === 'suffix-control')
    assert.equal(control.blockId, range.endParagraph.block.id)
    assert.deepEqual([control.startOffset, control.endOffset], [3, 4])
    assert.deepEqual(model.comments[thread.id].anchor, [{ blockId: range.endParagraph.block.id, startOffset: 3, endOffset: 4, text: 'B' }])
    assert.equal(current.blocks.at(-1).id, 'untouched')
    assert.deepEqual(model.blocks.map(block => runText(block.runs)), ['Body'])
  }
})

test('native block pageFields can be removed or added through the legacy API and locked cache failures preserve the full candidate', () => {
  const header = paragraph('header', 'A7B')
  setDocumentTextFields(header, [{ id: 'native-page', field: 'PAGE', instruction: 'PAGE', cachedResult: '7', startOffset: 1, endOffset: 2 }])
  const model = withBlockHeader([header])
  applySectionHeaderFooter(model, 'first', { pageFields: [] })
  assert.equal(runText(model.sectionHeaderFooters.first.storyContent.header.blocks[0].runs), 'AB')
  assert.equal(documentTextFields(model.sectionHeaderFooters.first.storyContent.header.blocks[0]).length, 0)
  applySectionHeaderFooter(model, 'first', { pageFields: [{ story: 'header', field: 'PAGE', instruction: 'PAGE', offset: 1, cachedResult: '9' }] })
  let section = resolveSectionHeaderFooter(model, 'first')
  assert.equal(storyBuffer(section, 'header').value, 'A\uFFFCB')
  applySectionHeaderFooter(model, 'first', { pageFields: section.pageFields.map(field => ({ ...field, locked: true })) })
  section = resolveSectionHeaderFooter(model, 'first')
  const before = cloneModel(model)
  assert.throws(() => applySectionHeaderFooter(model, 'first', { pageFields: section.pageFields.map(field => ({ ...field, cachedResult: '10' })) }), /锁定/)
  assert.deepEqual(model, before)
})

test('legacy field insertion preserves rich cache runs across paragraphs and stores real native endpoints', () => {
  const model = withBlockHeader([paragraph('header', 'AB')]), first = { ...paragraph('first-run', '1').runs[0], bold: true }
  const second = { ...paragraph('second-run', '\n2').runs[0], italic: true }
  const section = resolveSectionHeaderFooter(model, 'first')
  applySectionHeaderFooter(model, 'first', replaceStoryRange(section, 'header', 1, 1, {
    field: 'PAGE', instruction: 'PAGE', cachedResult: '1\n2', metadata: { officeStoryFieldCache: { version: 1, runs: [first, second] } },
  }, model))
  const current = documentModelForBlockHost(model, { kind: 'story', sectionId: 'first', story: 'header' }), range = documentTextFieldRanges(current)[0]
  assert.equal(storyBuffer(resolveSectionHeaderFooter(model, 'first'), 'header').value, 'A\uFFFCB')
  assert.equal(range.field.cachedResult, '1\n2')
  assert.equal(range.field.endBlockId, current.blocks[1].id)
  assert.equal(current.blocks[0].runs.find(run => run.text === '1').bold, true)
  assert.equal(current.blocks[1].runs.find(run => run.text === '2').italic, true)
  assert.equal(JSON.stringify(model).includes('expectedBlocks'), false)
  const studio = new OfficeStudio({ document: model, currentUserId: 'editor' })
  try {
    const document = new FDocument(studio, model.id)
    for (const snapshot of [document.save(), document.getSnapshot()]) {
      const encoded = JSON.stringify(snapshot)
      assert.equal(encoded.includes('expectedBlocks'), false)
      assert.equal(encoded.includes('blockEdits'), false)
    }
  } finally { studio.dispose() }
})

test('a plain header text setter retains independent native page fields inside its replaced literal range', () => {
  const header = paragraph('header', 'a7b8c')
  setDocumentTextFields(header, [{ id: 'first-page', field: 'PAGE', instruction: 'PAGE', cachedResult: '7', startOffset: 1, endOffset: 2 },
    { id: 'total-pages', field: 'NUMPAGES', instruction: 'NUMPAGES', cachedResult: '8', startOffset: 3, endOffset: 4 }])
  const model = withBlockHeader([header])
  model.contentControls = [{ id: 'cache-control', type: 'richText', blockId: header.id, startOffset: 1, endOffset: 2, lock: 'unlocked' }]
  applySectionHeaderFooter(model, 'first', { header: 'NEW' })
  const section = resolveSectionHeaderFooter(model, 'first')
  assert.equal(section.header, 'NEW')
  assert.equal(storyBuffer(section, 'header').value, 'NEW\uFFFC\uFFFC')
  assert.deepEqual(documentTextFields(section.storyContent.header.blocks[0]).map(field => field.id), ['first-page', 'total-pages'])
  assert.deepEqual(section.pageFields.map(field => field.cachedResult), ['7', '8'])
  assert.deepEqual([model.contentControls[0].startOffset, model.contentControls[0].endOffset], [3, 4])
})
