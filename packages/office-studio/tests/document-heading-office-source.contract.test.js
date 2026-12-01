// Parser DTO/domain/history contracts. Real DOCX bytes are covered by deferred
// Rust package drafts; these synthetic DTOs do not count as Office acceptance.
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FDocument } from '../src/api/facade.ts'
import { normalizeDocument } from '../src/parser/documentNormalizer.ts'
import { collapsedSelection } from '../src/features/document/model/document-model.ts'
import { documentHeadingVisibility } from '../src/features/document/headings/heading-collapse.ts'

const WORD = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const W15 = 'http://schemas.microsoft.com/office/word/2012/wordml'
function paragraph(id, collapsed, heading = true) {
  return { id, type: 'paragraph', content: id, details: { kind: 'paragraph', ...(heading ? { headingLevel: 1 } : {}),
    ...(collapsed === undefined ? {} : { headingCollapsed: collapsed }), inlines: [{ type: 'text', text: id }],
    sourceFormat: { version: 1, propertiesXml: `<w:pPr><w15:collapsed w:val="${collapsed ? 1 : 0}" w15:authorHint="keep"/></w:pPr>`, namespaces: { w: WORD, w15: W15 } } } }
}
function envelope(blocks) {
  return { schemaVersion: 1, parserVersion: 'draft', format: 'docx', fileName: 'heading-source.docx', size: 1, model: 'document',
    payload: { modelType: 'document', data: { documentId: 'heading-native', blocks } }, diagnostics: { warnings: [], errors: [], capabilities: [] } }
}

test('native direct/inherited booleans retain explicit false and unknown source without consulting the source XML string', () => {
  const source = envelope([paragraph('folded', true), paragraph('open', false), paragraph('unset', undefined)]), before = structuredClone(source)
  // DTO is authoritative: deliberately retained stale XML must not change false.
  source.payload.data.blocks[1].details.sourceFormat.propertiesXml = '<w:pPr><w15:collapsed w15:authorHint="keep"/></w:pPr>'
  const model = normalizeDocument(source)
  assert.equal(model.blocks[0].metadata.headingCollapsed, true)
  assert.equal(model.blocks[1].metadata.headingCollapsed, false)
  assert.equal(Object.hasOwn(model.blocks[2].metadata, 'headingCollapsed'), false)
  assert.equal(model.blocks[1].metadata.source.details.sourceFormat.propertiesXml, '<w:pPr><w15:collapsed w15:authorHint="keep"/></w:pPr>')
  assert.deepEqual(source.payload.data.blocks[0], before.payload.data.blocks[0])
  assert.equal(model.modified, false)
})

test('table paragraph normalization keeps each real cell flag on its own stable paragraph', () => {
  const source = envelope([{ id: 'table', type: 'table', details: { rowCount: 1, columnCount: 2 }, children: [
    { id: 'left-cell', type: 'table_cell', details: { rowIndex: 0, columnIndex: 0, rowSpan: 1, columnSpan: 1 }, children: [paragraph('left', true), paragraph('left-body', undefined, false)] },
    { id: 'right-cell', type: 'table_cell', details: { rowIndex: 0, columnIndex: 1, rowSpan: 1, columnSpan: 1 }, children: [paragraph('right', false), paragraph('right-body', undefined, false)] },
  ] }])
  const before = structuredClone(source), model = normalizeDocument(source)
  const [left, right] = model.blocks[0].metadata.table.rows[0].cells
  assert.equal(left.blocks[0].id, 'left')
  assert.equal(left.blocks[0].metadata.headingCollapsed, true)
  assert.equal(right.blocks[0].metadata.headingCollapsed, false)
  assert.deepEqual(source, before)
  model.metadata.documentFlavor = 2
  const visibility = documentHeadingVisibility(model)
  assert.equal(visibility.hiddenOwners.get('left-body'), 'left')
  assert.equal(visibility.hiddenOwners.has('right-body'), false)
})

test('traditional import retains flags and full layout content while modern mode applies the existing collapse projection', () => {
  const model = normalizeDocument(envelope([paragraph('heading', true), paragraph('body', undefined, false), paragraph('next', false)]))
  assert.equal(documentHeadingVisibility(model).hiddenOwners.size, 0)
  assert.equal(model.blocks[0].metadata.headingCollapsed, true)
  model.metadata.documentFlavor = 2
  assert.equal(documentHeadingVisibility(model).hiddenOwners.get('body'), 'heading')
  model.metadata.documentFlavor = 1
  assert.equal(documentHeadingVisibility(model).hiddenOwners.size, 0)
  assert.equal(model.blocks[0].metadata.headingCollapsed, true)
})

test('editing imported collapse uses the existing history and public reopen without mutating retained native properties', () => {
  const model = normalizeDocument(envelope([paragraph('heading', true), paragraph('body', undefined, false), paragraph('next', false)]))
  model.metadata.documentFlavor = 2
  const original = structuredClone(model.blocks[0].metadata.source), studio = new OfficeStudio({ document: model, currentUserId: 'editor' })
  let reopened
  try {
    studio.activateDocument(model.id)
    const api = new FDocument(studio, model.id)
    api.setInputSelection(collapsedSelection({ blockId: 'heading', offset: 0 }))
    assert.equal(api.setHeadingCollapsed('heading', false), true)
    assert.equal(api.getModel().blocks[0].metadata.headingCollapsed, false)
    assert.deepEqual(api.getModel().blocks[0].metadata.source, original)
    api.undo(); assert.equal(api.getModel().blocks[0].metadata.headingCollapsed, true)
    api.redo(); assert.equal(api.getModel().blocks[0].metadata.headingCollapsed, false)
    const snapshot = structuredClone(api.save())
    assert.equal(snapshot.body.paragraphs.find(paragraph => paragraph.paragraphId === 'heading').headingCollapsed, false)
    reopened = new OfficeStudio({ document: snapshot, currentUserId: 'editor' }); reopened.activateDocument(model.id)
    const next = new FDocument(reopened, model.id)
    assert.equal(next.getModel().blocks[0].metadata.headingCollapsed, false)
    assert.deepEqual(next.getModel().blocks[0].metadata.source, original)
  } finally { reopened?.dispose(); studio.dispose() }
})

test('native nonboolean flags fail normalization before stale source can silently become a visible fold state', () => {
  for (const invalid of [null, 0, 1, 'true', 'false', [], {}]) {
    const source = envelope([paragraph('invalid', invalid)]), before = structuredClone(source)
    assert.throws(() => normalizeDocument(source), /折叠属性必须为布尔值/)
    assert.deepEqual(source, before)
  }
})
