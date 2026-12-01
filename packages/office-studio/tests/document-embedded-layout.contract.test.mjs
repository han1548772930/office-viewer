import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FDocument } from '../src/api/facade.ts'
import { createParagraph, createTable, collapsedSelection, findDocumentBlock, runText, textTargets } from '../src/features/document/model/document-model.ts'
import { layoutDocument, emptyLayout } from '../src/features/document/layout/document-layout.ts'
import { documentEmbeddedBlockHeight, documentEmbeddedLayoutFrames, documentEmbeddedViewportFrames,
  DOCUMENT_EMBEDDED_LAYOUT } from '../src/features/document/layout/document-embedded-layout.ts'
import { OFFICE_EMBEDDED_DOC_BLOCK } from '../src/domain/office-embedded-anchor.ts'
import { projectDocumentStoryBlocks } from '../src/features/document/model/document-story-blocks.ts'
import { documentModelForBlockHost } from '../src/features/document/services/document-block-host.ts'
import { EMPTY_SECTION_HEADER_FOOTER } from '../src/features/document/services/section-header-footer.ts'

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
