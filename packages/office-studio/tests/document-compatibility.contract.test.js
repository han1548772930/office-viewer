import assert from 'node:assert/strict'
import { onTestFinished, test } from 'vitest'
import { documentCompatibilityMode, normalizeDocumentCompatibility } from '../src/features/document/model/document-compatibility.ts'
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
  const native = envelope({ version: 1, mode: 14, sourceXml }), original = structuredClone(native), model = normalizeDocument(native)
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
    { version: 1, mode: '14' }, { version: 1, mode: 0x1_0000_0000 }, { version: 1, sourceXml: null }, { version: 1, unexpected: true }]) {
    assert.throws(() => normalizeDocumentCompatibility(value))
    assert.throws(() => normalizeDocument(envelope(value)))
    assert.throws(() => readOfficeDocumentSnapshotSource({ version: 1, metadata: { documentCompatibility: value } }))
  }
})
