// Deferred contracts: literal Word code is provenance, never editable text.
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, createRun } from '../src/features/document/model/document-model.ts'
import { documentTextFieldRanges, setDocumentTextFields, remapDocumentTextFieldIds,
  transformDocumentTextFieldsForBlockRangeEdit } from '../src/features/document/model/document-text-fields.ts'
import { documentFieldInstructionPacket } from '../src/features/document/model/document-field-instruction-packet.ts'
import { projectDocumentClipboardTextRanges } from '../src/features/document/services/document-clipboard-ranges.ts'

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
