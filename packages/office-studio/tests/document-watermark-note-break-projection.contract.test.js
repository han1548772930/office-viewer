import assert from 'node:assert/strict'
import { writeFileSync } from 'node:fs'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph } from '../src/features/document/model/document-model.ts'
import { projectDocumentStoryBlocks } from '../src/features/document/model/document-story-blocks.ts'
import { insertDocumentNote } from '../src/features/document/notes/document-note-editing.ts'
import { setDocumentNoteSettings } from '../src/features/document/notes/document-note-settings.ts'
import { layoutDocument } from '../src/features/document/layout/document-layout.ts'
import { documentHasAuthoredNotePageBreaks, documentWatermarkNoteBreakProjections } from '../src/features/document/watermark/document-watermark-note-break-projection.ts'
import { documentWatermarkPageAnchors } from '../src/features/document/watermark/document-watermark-page-anchors.ts'
import { createSheetWatermark } from '../src/features/sheet-watermark/sheet-watermark-model.ts'

const measurements = [], columnMeasurements = [], measurer = { measure: text => [...text].length * 6 }
const story = blocks => projectDocumentStoryBlocks({ blocks, runs: [], paragraphs: [] }, 'display').content
function paragraph(id, text = '') {
  const block = createParagraph(text, { fontFamily: 'Arial', fontSize: 11 })
  block.id = id; block.runs[0].id = `${id}-run`
  block.style = { ...block.style, spacingRule: 'exact', lineHeight: 20, spaceBefore: 0, spaceAfter: 0, wordWrap: true }
  return block
}
function fixture(kind, height, breaks) {
  const model = createBlankDocument(); model.id = `${kind}-${height}-${breaks}`
  model.blocks = [paragraph('reference', 'Note reference')]
  model.page = { width: 320, height, marginTop: 20, marginBottom: 20, marginLeft: 20, marginRight: 20 }
  model.sectionSetup = { marginHeader: 5, marginFooter: 5 }
  const point = { blockId: 'reference', offset: 'Note reference'.length }
  const blocks = [...Array.from({ length: breaks }, (_, index) => ({ ...paragraph(`break-${index}`), type: 'pageBreak', runs: [] })),
    paragraph('author', `${kind} author`)]
  insertDocumentNote(model, { anchor: point, focus: point }, kind, { noteId: 'note', content: story(blocks) })
  setDocumentNoteSettings(model, kind, { separator: story([]), continuationSeparator: story([]), continuationNotice: story([]),
    ...(kind === 'footnote' ? { columnCount: 1 } : {}) })
  return model
}

for (const kind of ['footnote', 'endnote']) for (const height of [200, 400, 800, 1123]) for (const breaks of [1, 2]) {
  test(`${kind}, ${height}px, ${breaks} breaks publishes its actual remaining columns`, () => {
    const model = fixture(kind, height, breaks), before = structuredClone(model), layout = layoutDocument(model, measurer)
    const projections = documentWatermarkNoteBreakProjections(model, layout)
    assert.equal(layout.pages.length, breaks + 1)
    assert.equal(projections.length, breaks)
    assert.deepEqual(model, before)
    for (const [index, projection] of projections.entries()) {
      assert.equal(projection.noteKind, kind); assert.equal(projection.noteId, 'note')
      assert.equal(projection.beforePageIndex, index); assert.equal(projection.afterPageIndex, index + 1)
      assert.ok(projection.availableHeight > 0 && projection.availableHeight <= height - 40)
      assert.equal(projection.pageHeight, height)
    }
    measurements.push({ kind, height, breaks, pages: layout.pages.length, projections })
    if (process.env.OFFICE_DOCS_NOTE_GEOMETRY_OUTPUT) writeFileSync(process.env.OFFICE_DOCS_NOTE_GEOMETRY_OUTPUT,
      JSON.stringify(measurements, null, 2), 'utf8')
  })
}

test('note break projections reject mismatched author nodes, missing columns and stale page geometry', () => {
  const model = fixture('footnote', 200, 1), layout = layoutDocument(model, measurer)
  const content = layout.auxiliaryContent.find(content => content.sourceBreaks?.some(source => source.side === 'before'))
  for (const change of ['column', 'page', 'node']) {
    const current = structuredClone(layout), author = structuredClone(model)
    const target = current.auxiliaryContent.find(item => item === content || item.sourceBreaks?.some(source => source.side === 'before'))
    if (change === 'column') target.columns = []
    else if (change === 'page') current.pages[0].height = Number.NaN
    else author.footnotes.note.content.blocks.find(block => block.type === 'pageBreak').type = 'divider'
    assert.throws(() => documentWatermarkNoteBreakProjections(author, current), /来源无效/)
  }
  assert.throws(() => documentWatermarkNoteBreakProjections(model, { ...layout,
    inspectionHost: { kind: 'note', noteKind: 'footnote', noteId: 'note' } }), /检查页/)
})

test.each(['footnote', 'endnote'])('ordinary %s export and watermark export share the same actual note break plan', kind => {
  const model = fixture(kind, 400, 2), layout = layoutDocument(model, measurer), before = structuredClone(model)
  assert.equal(documentHasAuthoredNotePageBreaks(model), true)
  const plain = documentWatermarkPageAnchors(model, { version: 1, rules: [] }, layout)
  const author = { version: 1, rules: [{ id: 'watermark', scope: { kind: 'pages', startPage: 2, endPage: 3 },
    layer: 'behindText', watermark: createSheetWatermark('text', { content: 'Note pages' }) }] }
  const painted = documentWatermarkPageAnchors(model, author, layout)
  assert.deepEqual(plain.noteBreakProjections, painted.noteBreakProjections)
  assert.equal(plain.noteBreakProjections.length, 2)
  assert.deepEqual(plain.anchors, [])
  assert.deepEqual(plain.unprojectedPages, [])
  assert.deepEqual(model, before)
  const empty = createBlankDocument()
  assert.equal(documentHasAuthoredNotePageBreaks(empty), false)
  assert.deepEqual(documentWatermarkPageAnchors(empty, { version: 1, rules: [] }, layoutDocument(empty, measurer)),
    { anchors: [], unprojectedPages: [] })
})

for (const columns of [2, 3]) for (const height of [200, 400]) for (const breaks of [1, 2]) {
  test(`endnote, ${columns} columns, ${height}px, ${breaks} breaks retains physical page transitions`, () => {
    const model = fixture('endnote', height, breaks)
    model.sectionSetup = { ...model.sectionSetup, columnCount: columns, columnGap: 48 }
    const before = structuredClone(model), layout = layoutDocument(model, measurer)
    const projections = documentWatermarkNoteBreakProjections(model, layout)
    assert.equal(layout.pages.length, breaks + 1)
    assert.equal(projections.length, breaks)
    assert.deepEqual(model, before)
    const bodyLine = layout.lines.find(line => !line.host && line.target.blockId === 'reference')
    const bodyPage = layout.pages.find(page => page.index === bodyLine.page)
    const bodySection = bodyPage.sections.find(section => section.fragment === bodyLine.sectionFragment)
    assert.equal(bodySection.columns.length, columns)
    const sources = projections.map(projection => {
      const content = layout.auxiliaryContent.find(content => content.sourceBreaks?.some(source =>
        source.blockId === projection.blockId && source.side === 'before'))
      const cursor = content.sourceBreaks.find(source => source.blockId === projection.blockId && source.side === 'before')
      const page = layout.pages.find(page => page.index === projection.beforePageIndex)
      const section = page.sections.find(section => section.fragment === cursor.sectionFragment)
      const column = content.columns.find(column => column.index === cursor.column)
      // Each projection belongs to one physical fragment of the destination section.
      assert.equal(section.columns.length, columns)
      assert.equal(content.columns.length, 1)
      const destination = section.columns.find(item => item.index === cursor.column)
      assert.equal(column.width, destination.width)
      assert.equal(column.x, destination.x)
      assert.equal(projection.columnWidth, destination.width)
      assert.ok(projection.columnWidth > 0 && projection.columnWidth < page.content.width)
      assert.equal(projection.availableHeight, destination.y + destination.height - cursor.y)
      assert.equal(projection.afterPageIndex, projection.beforePageIndex + 1)
      return { projection, column, noteColumns: section.columns }
    })
    columnMeasurements.push({ kind: 'endnote', columns, height, breaks, pages: layout.pages.length,
      bodyColumns: bodySection.columns, sources })
    if (process.env.OFFICE_DOCS_NOTE_MULTI_COLUMN_OUTPUT) writeFileSync(process.env.OFFICE_DOCS_NOTE_MULTI_COLUMN_OUTPUT,
      JSON.stringify(columnMeasurements, null, 2), 'utf8')
  })
}
