import assert from 'node:assert/strict'
import { onTestFinished, test } from 'vitest'
import { documentCompatibilityMode, documentNoTabHangIndent, normalizeDocumentCompatibility } from '../src/features/document/model/document-compatibility.ts'
import { createParagraph } from '../src/features/document/model/document-model.ts'
import { layoutDocument } from '../src/features/document/layout/document-layout.ts'
import { normalizeDocument } from '../src/parser/documentNormalizer.ts'
import { readOfficeDocumentSnapshotSource } from '../src/api/document-snapshot-source.ts'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FDocument } from '../src/api/facade.ts'

// Drafts only: native/WASM/browser validation remains deferred.
const sourceXml = '<w:compat xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:useFELayout/></w:compat>'
function envelope(compatibility) {
  return { schemaVersion: 1, parserVersion: 'draft', format: 'docx', fileName: 'compatibility.docx', size: 1, model: 'document',
    payload: { modelType: 'document', data: { documentId: 'native-compatibility', documentCompatibility: compatibility,
      blocks: [{ id: 'paragraph', type: 'paragraph', content: 'Native', details: { kind: 'paragraph', inlines: [{ type: 'text', text: 'Native' }] } }] } },
    diagnostics: { warnings: [], errors: [], capabilities: [] } }
}

test('native compatibility has a single metadata owner and survives public save/reopen', () => {
  const native = envelope({ version: 1, mode: 14, doNotExpandShiftReturn: true, sourceXml }), original = structuredClone(native), model = normalizeDocument(native)
  assert.equal(documentCompatibilityMode(model), 14)
  assert.equal(model.metadata.source.documentCompatibility, undefined)
  assert.deepEqual(native, original)
  const studio = new OfficeStudio({ document: model }); onTestFinished(() => studio.dispose())
  const document = new FDocument(studio, model.id), saved = document.save()
  const reopened = new OfficeStudio({ document: saved }); onTestFinished(() => reopened.dispose())
  assert.deepEqual(new FDocument(reopened, model.id).getModel().metadata.documentCompatibility, native.payload.data.documentCompatibility)
})

test('absent and explicit modes keep SDK defaults without inventing source settings', () => {
  assert.equal(documentCompatibilityMode({ metadata: {} }), 12)
  assert.equal(documentCompatibilityMode({ metadata: { documentCompatibility: { version: 1 } } }), 12)
  for (const mode of [0, 12, 14, 15, 16, 0xffff_ffff]) {
    assert.equal(documentCompatibilityMode(normalizeDocument(envelope({ version: 1, mode }))), mode)
  }
})

test('invalid native and public compatibility controls are rejected', () => {
  for (const value of [null, [], { version: 2 }, { version: 1, mode: -1 }, { version: 1, mode: 14.5 },
    { version: 1, mode: '14' }, { version: 1, mode: 0x1_0000_0000 }, { version: 1, sourceXml: null }, { version: 1, unexpected: true },
    { version: 1, doNotExpandShiftReturn: 1 }, { version: 1, noTabHangInd: null }, { version: 1, noTabHangInd: 1 }, { version: 1, noTabHangInd: 'true' }]) {
    assert.throws(() => normalizeDocumentCompatibility(value))
    assert.throws(() => normalizeDocument(envelope(value)))
    assert.throws(() => readOfficeDocumentSnapshotSource({ version: 1, metadata: { documentCompatibility: value } }))
  }
})

test('typed native hanging-tab compatibility survives public snapshots without interpreting retained XML', () => {
  for (const enabled of [true, false]) {
    const native = envelope({ version: 1, mode: 14, noTabHangInd: enabled, sourceXml }), model = normalizeDocument(native)
    assert.equal(documentNoTabHangIndent(model), enabled)
    model.metadata.documentStyle = { compatibilityFlags: { noTabHangInd: enabled ? 0 : 1 } }
    assert.equal(documentNoTabHangIndent(model), enabled, 'the typed native setting is authoritative')
    const studio = new OfficeStudio({ document: model }); onTestFinished(() => studio.dispose())
    const saved = new FDocument(studio, model.id).save(), reopened = new OfficeStudio({ document: saved })
    onTestFinished(() => reopened.dispose())
    assert.equal(documentNoTabHangIndent(new FDocument(reopened, model.id).getModel()), enabled)
  }
  const old = normalizeDocument(envelope({ version: 1, sourceXml: sourceXml.replace('useFELayout', 'noTabHangInd') }))
  assert.equal(documentNoTabHangIndent(old), undefined, 'JavaScript only consumes typed flags and retains old XML')
  assert.equal(documentNoTabHangIndent({ metadata: { source: { documentStyle: { compatibilityFlags: { noTabHangInd: 1 } } } } }), true)
  assert.equal(documentNoTabHangIndent({ metadata: { documentStyle: { compatibilityFlags: { noTabHangInd: 0 } } } }), false)
})

test('only a manual line break with the Word compatibility flag suppresses justification', () => {
  const model = normalizeDocument(envelope({ version: 1 }))
  model.page = { width: 200, height: 500, marginLeft: 40, marginRight: 40, marginTop: 20, marginBottom: 20 }
  const block = createParagraph('A B\u2028C D E F G H I J K L M N O P')
  block.style.align = 'justify'
  model.blocks = [block]
  const spaces = () => layoutDocument(model, { measure: text => [...text].length * 8 }).lines
    .filter(line => line.target.blockId === block.id).map(line => line.glyphs.find(glyph => glyph.text === ' '))
  assert.ok(spaces()[0].width > 8)
  model.metadata.documentStyle = { compatibilityFlags: { doNotExpandShiftReturn: 1 } }
  assert.equal(spaces()[0].width, 8)
  model.metadata.documentCompatibility = { version: 1, doNotExpandShiftReturn: false }
  assert.ok(spaces()[0].width > 8)
  model.metadata.documentCompatibility.doNotExpandShiftReturn = true
  const [manual, wrapped] = spaces()
  assert.equal(manual.width, 8)
  assert.ok(wrapped.width >= wrapped.naturalWidth)
})
