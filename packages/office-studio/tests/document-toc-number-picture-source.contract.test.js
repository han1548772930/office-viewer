// Deferred current SEQ / source selection contracts; no browser or Word acceptance.
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph } from '../src/features/document/model/document-model.ts'
import { setDocumentTextFields, documentTextFields } from '../src/features/document/model/document-text-fields.ts'
import { documentTocNumberPictureSources, documentTocNumberPictureResolver } from '../src/features/document/toc/document-toc-number-picture-source.ts'
import { documentTocSequenceNumber } from '../src/features/document/toc/document-toc-sequence-number.ts'
import { documentTocPageReferenceResult } from '../src/features/document/toc/document-toc-instructions.ts'

function sequence(id, value, instruction = 'SEQ Figure', metadata) {
  const block = createParagraph(value); block.id = id
  setDocumentTextFields(block, [{ id: id + '-field', field: 'SEQ', instruction, cachedResult: 'stale-999', startOffset: 0, endOffset: value.length, ...(metadata ? { metadata } : {}) }])
  return block
}
function fixture() {
  const model = createBlankDocument(), first = sequence('first', '2'), closest = sequence('closest', 'IV', 'SEQ "Figure" \\* ROMAN')
  const origin = createParagraph('9'); origin.id = 'origin'
  setDocumentTextFields(origin, [{ id: 'page', field: 'PAGEREF', instruction: 'PAGEREF _TocHeading \\# "\'Page \'000\' — Figure \'`figure`"', startOffset: 0, endOffset: 1 }])
  model.blocks = [first, closest, origin, sequence('later', '88')]
  return { model, first, closest, origin, field: documentTextFields(origin)[0] }
}

test.each([
  ['SEQ Figure', '7', '7'], ['SEQ Figure \\* ROMAN', 'IV', '4'], ['SEQ Figure \\* roman', 'vi', '6'],
  ['SEQ Figure \\* ALPHABETIC', 'AA', '27'], ['SEQ Figure \\* HEX', '10', '16'],
  ['SEQ Figure \\* Ordinal', '21st', '21'], ['SEQ Figure \\* CardText', 'one thousand two hundred thirty-four', '1234'],
  ['SEQ Figure \\* OrdText', 'twenty-first', '21'], ['SEQ Figure \\# "\'Figure \'000"', 'Figure 007', '7'],
  ['SEQ Figure \\# "000"', '000', '0'],
])('numbered-item source %j decodes its current %j result using the actual numeric format', (instruction, value, expected) => {
  assert.equal(documentTocSequenceNumber({ instruction, field: 'SEQ' }, value), expected)
})

test('a picture resolves the nearest preceding SEQ and uses current runs rather than cachedResult', () => {
  const { model, closest, field } = fixture(), before = structuredClone(model)
  assert.deepEqual(documentTocNumberPictureSources(model, field).map(range => range.block.id), [closest.id])
  const resolver = documentTocNumberPictureResolver(model, field)
  assert.equal(resolver('FIGURE'), '4'); assert.equal(resolver('missing'), undefined)
  assert.equal(documentTocPageReferenceResult(field, 9, undefined, undefined, resolver), 'Page 009 — Figure 4')
  assert.deepEqual(model, before)
})

test('instruction-nested SEQ is not a displayed numbered-item source', () => {
  const { model, field } = fixture(), hidden = sequence('instruction', '88', 'SEQ Figure', { source: { parentFieldId: 'instruction-parent', nestedInInstruction: true } })
  setDocumentTextFields(hidden, [{ id: 'instruction-parent', field: 'IF', startOffset: 0, endOffset: 2, containsNestedFields: true }, ...documentTextFields(hidden)])
  model.blocks.splice(2, 0, hidden)
  assert.equal(documentTocNumberPictureResolver(model, field)('Figure'), '4')
})

test('a later numbered item and a missing field cannot substitute for a removed preceding source', () => {
  const { model, origin, field } = fixture(); model.blocks = model.blocks.slice(2)
  assert.throws(() => documentTocNumberPictureSources(model, field), /尚未映射/)
  model.blocks = model.blocks.filter(block => block.id !== origin.id)
  assert.throws(() => documentTocNumberPictureSources(model, field), /已不存在/)
})

test.each([
  ['SEQ Figure \\* ROMAN', '4'], ['SEQ Figure \\* ALPHABETIC', 'AB'], ['SEQ Figure', ''],
  ['SEQ Figure', 'unmapped'], ['SEQ Figure \\# "x##"', '492'], ['SEQ Figure \\s 10', '1'],
  ['SEQ Figure \\unknown', '1'], ['SEQ Figure', '9007199254740992'],
])('unproved SEQ %j / %j retains the existing picture result instead of guessing a number', (instruction, value) => {
  assert.throws(() => documentTocSequenceNumber({ instruction, field: 'SEQ' }, value))
})
