import assert from 'node:assert/strict'
import { onTestFinished, test } from 'vitest'
import { normalizeDocumentTocStyleSource, documentTocStyleSource, documentNativeTocHyperlinkFont } from '../src/features/document/toc/document-toc-native-font.ts'
import { normalizeDocument } from '../src/parser/documentNormalizer.ts'
import { readOfficeDocumentSnapshotSource } from '../src/api/document-snapshot-source.ts'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FDocument } from '../src/api/facade.ts'

// Deferred typed-source and public snapshot contracts; no native/browser acceptance.
const source = { version: 1, hyperlinkStyleId: 'CustomLink', hyperlinkFont: {
  fontFamily: 'Georgia', eastAsiaFontFamily: '宋体', eastAsiaFontTheme: 'minorEastAsia', fontHint: 'eastAsia',
} }
function envelope(value) {
  return { schemaVersion: 1, parserVersion: 'draft', format: 'docx', fileName: 'toc-font.docx', size: 1, model: 'document',
    payload: { modelType: 'document', data: { documentId: 'native-toc-font', documentTocStyleSource: value,
      blocks: [{ id: 'p', type: 'paragraph', content: 'Native', details: { kind: 'paragraph', inlines: [{ type: 'text', text: 'Native' }] } }] } },
    diagnostics: { warnings: [], errors: [], capabilities: [] } }
}

test('native character font is validated once and survives the public snapshot lifecycle', () => {
  const input = envelope(source), before = structuredClone(input), model = normalizeDocument(input)
  assert.deepEqual(documentTocStyleSource(model), source)
  assert.equal(model.metadata.source.documentTocStyleSource, undefined)
  assert.deepEqual(documentNativeTocHyperlinkFont(model, true), { fontFamily: 'Georgia', eastAsiaFontFamily: '宋体' })
  assert.deepEqual(input, before)
  const studio = new OfficeStudio({ document: model }); onTestFinished(() => studio.dispose())
  const saved = new FDocument(studio, model.id).save(), reopened = new OfficeStudio({ document: saved })
  onTestFinished(() => reopened.dispose())
  assert.deepEqual(documentTocStyleSource(new FDocument(reopened, model.id).getModel()), source)
  assert.deepEqual(readOfficeDocumentSnapshotSource({ version: 1, metadata: { documentTocStyleSource: source } }).metadata.documentTocStyleSource, source)
})

test('absent, unfonted and disabled hyperlinks keep their sparse source contract', () => {
  assert.equal(normalizeDocumentTocStyleSource(undefined), undefined)
  assert.equal(documentTocStyleSource({ metadata: {} }), undefined)
  assert.equal(documentNativeTocHyperlinkFont({ metadata: { documentTocStyleSource: { version: 1 } } }, true), undefined)
  assert.equal(documentNativeTocHyperlinkFont({ metadata: { documentTocStyleSource: source } }, false), undefined)
  assert.deepEqual(documentTocStyleSource({ metadata: { source: { documentTocStyleSource: source } } }), source)
})

test('multiline native diagnostics remain readable without becoming an empty font', () => {
  const unresolved = { version: 1, unresolved: 'declared styles.xml\ncould not be read\r\n\tXML error' }
  assert.deepEqual(normalizeDocumentTocStyleSource(unresolved), unresolved)
  assert.deepEqual(normalizeDocument(envelope(unresolved)).metadata.documentTocStyleSource, unresolved)
  assert.throws(() => documentNativeTocHyperlinkFont({ metadata: { documentTocStyleSource: unresolved } }, true), RangeError)
  assert.equal(documentNativeTocHyperlinkFont({ metadata: { documentTocStyleSource: unresolved } }, false), undefined)
})

test('invalid native and public font contexts reject unsupported fields and control values', () => {
  for (const value of [null, [], { version: 2 }, { version: 1, extra: true }, { version: 1, hyperlinkStyleId: '' },
    { version: 1, hyperlinkStyleId: 'x'.repeat(1025) }, { version: 1, hyperlinkFont: null },
    { version: 1, hyperlinkFont: [] }, { version: 1, hyperlinkFont: { color: '#ff0000' } },
    { version: 1, hyperlinkFont: { fontFamily: 'Georgia\nArial' } }, { version: 1, hyperlinkFont: { fontFamily: 12 } },
    { version: 1, unresolved: 'bad\u0000resource' }, { version: 1, unresolved: 'x'.repeat(65537) }]) {
    assert.throws(() => normalizeDocumentTocStyleSource(value), TypeError)
    assert.throws(() => normalizeDocument(envelope(value)), TypeError)
    assert.throws(() => readOfficeDocumentSnapshotSource({ version: 1, metadata: { documentTocStyleSource: value } }), TypeError)
  }
})
