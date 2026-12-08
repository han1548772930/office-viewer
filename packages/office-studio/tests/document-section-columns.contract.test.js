// Deferred fixed-source section columns, native DTO and public-body contracts.
import assert from 'node:assert/strict'
import { existsSync, readFileSync } from 'node:fs'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph } from '../src/features/document/model/document-model.ts'
import { documentSectionColumns, validateDocumentSectionColumns } from '../src/features/document/model/document-section-columns.ts'
import { applyDocumentSectionSetupPatch, documentEffectiveSectionSetup, prepareDocumentPageSetup } from '../src/features/document/services/document-settings.ts'
import { DocumentSectionFlow } from '../src/features/document/layout/document-section-flow.ts'
import { layoutDocument } from '../src/features/document/layout/document-layout.ts'
import { insertDocumentNote, updateDocumentNote } from '../src/features/document/notes/document-notes.ts'
import { documentSectionSetupFromBody, documentSectionSetupToBody } from '../src/api/document-body-section.ts'
import { documentToPublicSnapshot } from '../src/api/document-output.ts'
import { documentFromInput } from '../src/api/model-utils.ts'
import { FDocument } from '../src/api/facade.ts'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { createWasmTaskControl } from '../src/platform/wasm/task-protocol.ts'
import { normalizeParsedDocumentSectionGeometry } from '../src/parser/documentSectionGeometry.ts'
import { normalizeDocument } from '../src/parser/documentNormalizer.ts'
import { nativeStructureEnvelope, copy } from './fixtures/document-native-structures.js'

const cases = JSON.parse(readFileSync(new URL('../../../tests/fixtures/docs/section-column-cases.json', import.meta.url), 'utf8'))
const measurer = { measure: text => Array.from(text).length * 10 }
const close = (actual, expected) => assert.ok(Math.abs(actual - expected) < 1e-6, `${actual} != ${expected}`)
const columns = [{ width: 100, paddingEnd: 20 }, { width: 250, paddingEnd: 7 }]
const nativePrograms = ['wasm/office_parser', 'wasm-writer/office_writer'].map(path => ({
  js: new URL(`../../../public/${path}.js`, import.meta.url), wasm: new URL(`../../../public/${path}_bg.wasm`, import.meta.url),
}))
function model() {
  const document = createBlankDocument()
  document.page = { width: 600, height: 360, marginLeft: 50, marginRight: 50, marginTop: 30, marginBottom: 30 }
  document.blocks = [{ ...createParagraph('A'.repeat(500)), id: 'body' }]
  Object.assign(document.blocks[0].style, { spaceBefore: 0, spaceAfter: 0, lineHeight: 20, spacingRule: 'exact', wordWrap: true })
  return document
}

test('the same eight shared fixtures define requested widths, proportional fitting and actual Canvas column positions', () => {
  for (const current of cases) {
    const setup = { columnProperties: copy(current.columns) }, before = copy(setup)
    assert.deepEqual(documentSectionColumns(setup, current.available), current.fitted)
    assert.deepEqual(setup, before)
    const document = model(); document.page.width = current.available + 100; document.sectionSetup = setup
    const flow = new DocumentSectionFlow(document)
    assert.equal(flow.section.columns.length, current.fitted.length)
    flow.section.columns.forEach((column, index) => { close(column.width, current.fitted[index].width); close(column.x - flow.page.content.x, current.x[index]) })
    assert.deepEqual(document.sectionSetup, before)
  }
})

test('actual text wraps anew in its narrower and wider section columns without moving unmeasured lines between widths', () => {
  const document = model(); document.page = { ...document.page, width: 360, height: 120, marginTop: 20, marginBottom: 20 }
  document.sectionSetup = { columnProperties: [{ width: 80, paddingEnd: 20 }, { width: 160, paddingEnd: 0 }] }
  const before = copy(document), layout = layoutDocument(document, measurer), first = layout.pages[0].sections[0].columns
  assert.deepEqual(first.map(column => column.width), [80, 160]); close(first[1].x - first[0].x, 100)
  const lines = layout.lines.filter(line => line.page === 0 && line.target.blockId === 'body')
  assert.ok(lines.some(line => line.column === 0)); assert.ok(lines.some(line => line.column === 1 && line.end - line.start > 8))
  assert.ok(lines.filter(line => line.column === 0).every(line => line.end - line.start <= 8))
  assert.deepEqual(document, before)
})

test.each([['default', undefined], ['fixed', 'fixed'], ['auto', 'auto']])('public snapshot reopens document defaults and %s table layout without changing balanced object geometry', (_label, layoutMode) => {
  const input = documentFromInput(JSON.parse(readFileSync(new URL('../../../tests/fixtures/docs/continuous-object-columns.office.json', import.meta.url), 'utf8')))
  input.blocks.find(block => block.id === 'flow-image').metadata.image.height = 100
  if (layoutMode) input.blocks.find(block => block.id === 'object-table').metadata.table.style = { layout: layoutMode }
  const reopened = documentFromInput(documentToPublicSnapshot(input))
  assert.equal(reopened.defaultStyle?.text.fontFamily, input.defaultStyle.text.fontFamily)
  assert.equal(reopened.defaultStyle?.text.fontSize, input.defaultStyle.text.fontSize)
  assert.equal(reopened.defaultStyle?.paragraph.lineHeight, input.defaultStyle.paragraph.lineHeight)
  assert.equal(reopened.defaultStyle?.paragraph.spacingRule, input.defaultStyle.paragraph.spacingRule)
  const geometry = (source, glyphWidth) => {
    const layout = layoutDocument(source, { measure: text => Array.from(text).length * glyphWidth })
    return { sections: layout.pages.map(page => page.sections.map(section => ({ y: section.y, height: section.usedHeight }))),
      lines: layout.lines.map(line => ({ target: line.target, start: line.start, end: line.end, x: line.x, y: line.y, height: line.height })),
      cells: layout.cells.map(cell => ({ id: cell.cellId, x: cell.x, y: cell.y, width: cell.width, height: cell.height })),
      images: layout.images.map(image => ({ alt: image.alt, x: image.x, y: image.y, width: image.width, height: image.height })) }
  }
  for (const glyphWidth of [6, 7.2, 10, 12]) assert.deepEqual(geometry(reopened, glyphWidth), geometry(input, glyphWidth), `glyph width ${glyphWidth}`)
})

test.skipIf(!nativePrograms.every(({ js, wasm }) => existsSync(js) && existsSync(wasm)))('native DOCX and public import retain continuous section and editable nested columns in Canvas', async () => {
  const [parser, writer] = await Promise.all(nativePrograms.map(async ({ js, wasm }) => {
    const program = await import(/* @vite-ignore */ js.href)
    program.initSync({ module: readFileSync(wasm) })
    return program
  }))
  const input = JSON.parse(readFileSync(new URL('../../../tests/fixtures/docs/continuous-object-columns.office.json', import.meta.url), 'utf8'))
  const studio = new OfficeStudio({ document: input }), document = new FDocument(studio, input.id)
  let authored
  try {
    studio.activateDocument(input.id)
    const image = document.getImages().find(candidate => candidate.getImage()?.alt === 'Flow image')
    assert.ok(image?.setSize(90, 100)); assert.equal(document.undo(), true); assert.equal(document.redo(), true)
    authored = document.getModel()
  } finally { studio.dispose() }
  const output = await writer.write_office_utf8('document', new TextEncoder().encode(JSON.stringify(authored)),
    createWasmTaskControl('export', 'continuous-columns-write', input.id, 0), { format: 'docx' })
  let envelope
  try {
    const parsed = await parser.parse_document(output.copy_bytes(), 'continuous-columns.docx',
      createWasmTaskControl('parse', 'continuous-columns-read', input.id, 0))
    envelope = parsed.envelope
    assert.equal(envelope.format, 'docx')
  } finally { output.free() }
  const imported = normalizeDocument(envelope)
  const publicSnapshot = documentToPublicSnapshot(imported)
  const reopened = documentFromInput(publicSnapshot)
  for (const current of [imported, reopened]) {
    assert.equal(current.blocks.find(block => block.type === 'sectionBreak')?.sectionBreak?.type, 'continuous')
    assert.deepEqual(current.sectionSetup.columnProperties, [{ width: 100, paddingEnd: 20 }, { width: 240, paddingEnd: 0 }])
    const layout = layoutDocument(current, measurer), [first, next] = layout.pages[0].sections
    assert.ok(first && next, JSON.stringify(layout.pages.map(page => page.sections.map(section => ({ id: section.id, height: section.usedHeight })))))
    assert.equal(next.y, first.y + first.usedHeight)
    assert.deepEqual(layout.images.map(image => [image.alt, image.height]).sort(), [['Flow image', 100], ['Nested image', 24]])
    assert.ok(layout.cells.length > 0)
    assert.ok(layout.containers.some(container => container.kind === 'columns'))
  }
})

test('independent note or column-group frames override body columns and can also provide their own distinct widths', () => {
  const document = model(); document.sectionSetup = { columnProperties: copy(columns) }
  const base = new DocumentSectionFlow(document).page
  const equal = new DocumentSectionFlow(document, { pageFrame: () => ({ ...base, columnCount: 2, columnGap: 40 }) })
  assert.deepEqual(equal.section.columns.map(column => column.width), [230, 230])
  const explicit = new DocumentSectionFlow(document, { pageFrame: () => ({ ...base, columnProperties: [{ width: 150, paddingEnd: 30 }, { width: 300, paddingEnd: 0 }] }) })
  assert.deepEqual(explicit.section.columns.map(column => column.width), [150, 300]); close(explicit.section.columns[1].x - explicit.section.columns[0].x, 180)
})

test('section edits detach caller columns, retain unrelated section settings and explicitly replace unequal mode with equal mode', () => {
  const document = model(), boundary = { ...createParagraph(), id: 'next', type: 'sectionBreak', runs: [], sectionBreak: { type: 'nextPage', setup: { columnProperties: [{ width: 400, paddingEnd: 0 }] } } }
  document.blocks.push(boundary, createParagraph('Second'))
  const patch = { columnProperties: copy(columns) }, untouched = copy(boundary)
  applyDocumentSectionSetupPatch(document, 'first', patch); patch.columnProperties[0].width = 999
  assert.equal(document.sectionSetup.columnProperties[0].width, 100); assert.deepEqual(boundary, untouched)
  applyDocumentSectionSetupPatch(document, 'first', { marginLeft: 60 })
  assert.deepEqual(document.sectionSetup.columnProperties, columns)
  applyDocumentSectionSetupPatch(document, 'first', { columnCount: 2, columnGap: 30 })
  assert.equal(document.sectionSetup.columnProperties, undefined)
  assert.deepEqual(documentEffectiveSectionSetup(document, 'first').columns.map(column => column.width), [230, 230])
  assert.deepEqual(boundary, untouched)
})

test('section column validators reject malformed sizes, count conflicts and resource overflow before publishing a candidate', () => {
  for (const value of [[], Array.from({ length: 46 }, () => ({ width: 1, paddingEnd: 0 })), [{ paddingEnd: 0 }], [{ width: 10 }], [{ width: NaN, paddingEnd: 0 }], [{ width: Infinity, paddingEnd: 0 }], [{ width: 10, paddingEnd: -1 }], [{ width: '10', paddingEnd: 0 }]]) {
    assert.throws(() => validateDocumentSectionColumns(value))
  }
  const document = model(), before = copy(document)
  assert.throws(() => applyDocumentSectionSetupPatch(document, 'first', { columnCount: 1, columnProperties: columns }))
  assert.deepEqual(document, before)
  for (const available of [0, -1, Infinity, NaN]) assert.throws(() => documentSectionColumns({ columnProperties: columns }, available))
})

test('public body keeps all requested columns and unknown per-column properties in detached editable snapshots', () => {
  const setup = { width: 600, marginLeft: 50, marginRight: 50, columnProperties: copy(columns), columnSource: { version: 1, xml: '<w:cols/>' } }
  const source = { columnProperties: [{ width: 9, paddingEnd: 1, future: 'left' }, { width: 9, paddingEnd: 1, future: 'right' }], officeStudio: { future: 1 } }
  const output = documentSectionSetupToBody(setup, source)
  assert.deepEqual(output.columnProperties, columns.map((column, index) => ({ ...column, future: index ? 'right' : 'left' })))
  assert.equal(output.officeStudio.sectionColumnsMode, 'explicit'); assert.equal(output.officeStudio.future, 1)
  const restored = documentSectionSetupFromBody(output)
  assert.deepEqual(restored.columnProperties, columns); assert.deepEqual(restored.columnSource, setup.columnSource)
  restored.columnProperties[0].width = 321; restored.columnSource.xml = 'changed'
  assert.equal(output.columnProperties[0].width, 100); assert.equal(setup.columnSource.xml, '<w:cols/>')
  assert.equal(source.columnProperties[0].width, 9)
})

test('switching public body to equal mode recomputes equal native descriptors even when the old count and gaps are unchanged', () => {
  const source = { pageSize: { width: 600 }, marginLeft: 50, marginRight: 50,
    columnProperties: [{ width: 100, paddingEnd: 20, future: 1 }, { width: 380, paddingEnd: 0, future: 2 }], officeStudio: { sectionColumnsMode: 'explicit' } }
  const output = documentSectionSetupToBody({ columnCount: 2, columnGap: 20 }, source)
  assert.deepEqual(output.columnProperties, [{ width: 240, paddingEnd: 20, future: 1 }, { width: 240, paddingEnd: 0, future: 2 }])
  assert.equal(output.officeStudio.sectionColumnsMode, 'equal'); assert.equal(documentSectionSetupFromBody(output).columnProperties, undefined)
})

test('native DTO normalization keeps current requested columns and complete XML source without mutating parser ownership', () => {
  const geometry = { version: 1, width: 600, height: 360, marginLeft: 50, marginRight: 50, marginTop: 30, marginBottom: 30,
    columnCount: 2, columnGap: 48, columnProperties: copy(columns), columnSource: { version: 1, xml: '<w:cols xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>' } }
  const before = copy(geometry), normalized = normalizeParsedDocumentSectionGeometry(geometry)
  assert.deepEqual(normalized.columnProperties, columns); normalized.columnProperties[0].width = 150; normalized.columnSource.xml = 'different'
  assert.deepEqual(geometry, before)
  const { envelope } = nativeStructureEnvelope('quote'); envelope.payload.data.sectionLayout = [{ startNodeIndex: 0, headerSections: [], footerSections: [], geometry }]
  const document = normalizeDocument(envelope)
  assert.deepEqual(document.sectionSetup.columnProperties, columns); assert.deepEqual(document.sectionSetup.columnSource, before.columnSource)
  assert.deepEqual(layoutDocument(document, measurer).pages[0].sections[0].columns.map(column => column.width), [100, 250])
})

test('native DTO rejects version, source and numeric mismatches rather than silently creating equal columns', () => {
  for (const patch of [{ columnProperties: {} }, { columnProperties: [{ width: 100, paddingEnd: null }] }, { columnProperties: columns, columnCount: 1 }, { columnSource: { version: 2, xml: '' } }, { columnSource: { version: 1, xml: 'x'.repeat(1024 * 1024 + 1) } }]) {
    assert.throws(() => normalizeParsedDocumentSectionGeometry({ version: 1, ...patch }))
  }
})

test('page resizing refits retained author columns while preserving their requested dimensions for future edits', () => {
  const document = model(); document.sectionSetup = { columnProperties: [{ width: 400, paddingEnd: 40 }, { width: 600, paddingEnd: 10 }] }
  const before = copy(document), candidate = prepareDocumentPageSetup(document, { pageSize: { width: 400, height: 360 }, pageOrient: 0,
    documentFlavor: 1, marginTop: 30, marginBottom: 30, marginLeft: 50, marginRight: 50 })
  assert.deepEqual(document, before); assert.deepEqual(candidate.sectionSetup.columnProperties, before.sectionSetup.columnProperties)
  assert.deepEqual(documentEffectiveSectionSetup(candidate, 'first').columns, [{ width: 120, paddingEnd: 0 }, { width: 180, paddingEnd: 0 }])
})

test('ordinary and paginated footnote streams inherit real unequal columns even when the dormant global gap cannot form equal columns', () => {
  for (const paginatedSeparator of [false, true]) {
    const document = model(); document.blocks[0].runs[0].text = 'Reference'
    document.sectionSetup = { columnProperties: copy(columns), columnGap: 1000 }
    document.noteSettings = { footnote: { columnCount: 0, ...(paginatedSeparator ? { separator: {
      blocks: Array.from({ length: 20 }, (_, index) => {
        const paragraph = { ...createParagraph('Separator'), id: 'separator-' + index }
        Object.assign(paragraph.style, { spaceBefore: 0, spaceAfter: 0, lineHeight: 20, spacingRule: 'exact' })
        return paragraph
      }), runs: [], paragraphs: [], metadata: {},
    } } : {}) } }
    const caret = { blockId: 'body', offset: 4 }, inserted = insertDocumentNote(document, { anchor: caret, focus: caret }, 'footnote')
    updateDocumentNote(document, 'footnote', inserted.note.id, '注'.repeat(500))
    const layout = layoutDocument(document, measurer), widths = new Set(layout.auxiliaryContent.filter(content => content.host.kind === 'note' && content.host.noteId === inserted.note.id)
      .flatMap(content => content.columns.map(column => column.width)))
    assert.ok(widths.has(100)); assert.ok(widths.has(250))
    assert.deepEqual(document.sectionSetup.columnProperties, columns)
    if (paginatedSeparator) assert.ok(layout.diagnostics.some(diagnostic => diagnostic.code === 'DOCUMENT_NOTE_DECORATION_PAGINATED'))
  }
})
