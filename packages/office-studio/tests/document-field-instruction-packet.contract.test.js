// Deferred contracts: literal Word code is provenance, never editable text.
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, createRun } from '../src/features/document/model/document-model.ts'
import { documentTextFieldRanges, setDocumentTextFields, remapDocumentTextFieldIds,
  transformDocumentTextFieldsForBlockRangeEdit } from '../src/features/document/model/document-text-fields.ts'
import { documentFieldInstructionPacket } from '../src/features/document/model/document-field-instruction-packet.ts'
import { projectDocumentClipboardTextRanges } from '../src/features/document/services/document-clipboard-ranges.ts'
import { normalizeDocument } from '../src/parser/documentNormalizer.ts'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FDocument } from '../src/api/facade.ts'

function fixture() {
  const model = createBlankDocument()
  model.blocks = ['Before ', '', 'yes after'].map((text, index) => ({ ...createParagraph(), id: `p${index}`, runs: [createRun(text)] }))
  const at = (blockId, offset) => ({ blockId, offset, noteReferenceCount: 0 })
  setDocumentTextFields(model.blocks[2], [{ id: 'native-if', field: 'IF', instruction: 'IF 1 = 1 "yes" "no"',
    startOffset: 0, endOffset: 3, containsNestedFields: true, metadata: { source: { parentFieldId: null,
      instructionPacket: { version: 1, begin: at('p0', 7), hasSeparator: true,
        parts: [{ ...at('p0', 7), xml: '<w:r><w:instrText>IF 1 = 1 </w:instrText></w:r>' },
          { ...at('p1', 0), xml: '<w:r><w:instrText>"yes" "no"</w:instrText></w:r>' }] } } } }])
  return model
}
const packet = model => documentFieldInstructionPacket(documentTextFieldRanges(model)[0].field.metadata)

test('cross-paragraph code retains its positions without contributing to visible field results', () => {
  const model = fixture(), range = documentTextFieldRanges(model)[0]
  assert.equal(range.startParagraph.block.id, 'p2')
  assert.equal(range.absoluteEnd - range.absoluteStart, 3)
  assert.deepEqual(packet(model).parts.map(part => part.blockId), ['p0', 'p1'])
  assert.equal(model.blocks.map(block => block.runs.map(run => run.text).join('')).join('\n'), 'Before \n\nyes after')
})

test('native nested caches are hidden before Facade editing and retain literal packets through history and reopening', () => {
  const source = fixture(), field = source.blocks[2].metadata.documentTextFields.fields[0]
  field.metadata.source.instructionPacket.parts[0].xml = '<w:r><w:instrText>IF </w:instrText><w:fldChar w:fldCharType="begin"/><w:instrText>PAGE</w:instrText><w:fldChar w:fldCharType="separate"/><w:t>1</w:t><w:fldChar w:fldCharType="end"/><w:instrText> = 1 </w:instrText></w:r>'
  const raw = ['Before 1', '', 'yes after'].map((text, index) => ({ id: `p${index}`, type: 'paragraph', content: text,
    details: { kind: 'paragraph', style: {}, inlines: [{ type: 'text', text, start: 0, end: text.length, style: {} }],
      ...(index === 0 ? { hiddenFieldInstructions: { version: 1, ranges: [[7, 8]] } } : {}),
      ...(index === 2 ? { documentTextFields: source.blocks[2].metadata.documentTextFields } : {}) } }))
  const envelope = { schemaVersion: 1, parserVersion: 'fixture', format: 'docx', fileName: 'nested.docx', size: 1, model: 'document',
    diagnostics: {}, payload: { modelType: 'document', data: { documentId: 'nested-native-cache', blocks: raw } } }
  const before = structuredClone(envelope), model = normalizeDocument(envelope)
  assert.deepEqual(envelope, before)
  assert.equal(model.blocks.map(block => block.runs.map(run => run.text).join('')).join('\n'), 'Before \n\nyes after')
  assert.equal(packet(model).begin.offset, 7)
  const studio = new OfficeStudio({ document: model }); studio.activateDocument(model.id)
  let reopened
  try {
    const document = new FDocument(studio, model.id), selection = { anchor: { blockId: 'p0', offset: 0 }, focus: { blockId: 'p0', offset: 0 } }
    document.setInputSelection(selection)
    assert.equal(document.executeCommand({ id: 'doc.command.insert-text', text: '\u4e2d\u{1f600}' }, selection).changed, true)
    assert.equal(packet(document.getModel()).begin.offset, 10)
    assert.equal(document.undo(), true)
    assert.equal(document.getText(), 'Before \n\nyes after')
    assert.equal(document.redo(), true)
    reopened = new OfficeStudio({ document: document.save() })
    const actual = reopened.getDocumentModel(model.id)
    assert.equal(actual.blocks.map(block => block.runs.map(run => run.text).join('')).join('\n'), '\u4e2d\u{1f600}Before \n\nyes after')
    assert.equal(packet(actual).begin.offset, 10)
    assert.equal(packet(actual).parts[0].xml, field.metadata.source.instructionPacket.parts[0].xml)
  } finally { reopened?.dispose(); studio.dispose() }
})

test('editing an earlier paragraph shifts the retained delimiter and preserves the instruction XML', () => {
  const model = fixture(), p = model.blocks[0], xml = packet(model).parts.map(part => part.xml)
  transformDocumentTextFieldsForBlockRangeEdit([p], 0, 0, '中😀', [p], undefined, model)
  p.runs = [createRun('中😀Before ')]
  assert.equal(packet(model).begin.offset, 10)
  assert.deepEqual(packet(model).parts.map(part => part.xml), xml)
})

test('typing into a code-only paragraph moves code to the visible result boundary', () => {
  const model = fixture(), p = model.blocks[1]
  transformDocumentTextFieldsForBlockRangeEdit([p], 0, 0, 'Visible', [p], undefined, model)
  p.runs = [createRun('Visible')]
  assert.equal(packet(model).begin.blockId, 'p2')
  assert.ok(packet(model).parts.every(part => part.blockId === 'p2' && part.offset === 0))
  assert.equal(p.runs[0].text, 'Visible')
})

test('copying only a result keeps complete literal code at the copied result boundary', () => {
  const model = fixture(), source = model.blocks[2], copy = structuredClone(source)
  copy.runs = [createRun('yes')]
  projectDocumentClipboardTextRanges(model, [{ source, copy, start: 0, end: 3 }])
  const result = documentFieldInstructionPacket(copy.metadata.documentTextFields.fields[0].metadata)
  assert.equal(result.begin.blockId, copy.id)
  assert.ok(result.parts.every(part => part.blockId === copy.id && part.offset === 0))
  assert.deepEqual(result.parts.map(part => part.xml), packet(model).parts.map(part => part.xml))
})

test('whole-block copying remaps every code paragraph to destination identities', () => {
  const model = fixture(), map = new Map(model.blocks.map(block => [block.id, `copy-${block.id}`]))
  const copy = structuredClone(model.blocks[2])
  remapDocumentTextFieldIds(copy, map)
  const result = documentFieldInstructionPacket(copy.metadata.documentTextFields.fields[0].metadata)
  assert.equal(result.begin.blockId, 'copy-p0')
  assert.deepEqual(result.parts.map(part => part.blockId), ['copy-p0', 'copy-p1'])
})

test('malformed, stale, reversed and visible-content code ranges are rejected', () => {
  for (const mutate of [
    value => { value.version = 2 },
    value => { value.begin.blockId = 'gone' },
    value => { value.begin.offset = 6 },
    value => { value.parts.reverse() },
    value => { value.parts[0].offset = 6 },
    value => { value.parts = [] },
  ]) {
    const model = fixture()
    mutate(model.blocks[2].metadata.documentTextFields.fields[0].metadata.source.instructionPacket)
    assert.throws(() => documentTextFieldRanges(model))
  }
})
