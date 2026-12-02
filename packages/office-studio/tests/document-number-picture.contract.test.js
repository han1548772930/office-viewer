// Deferred Word field-picture and PAGEREF contracts; no runtime acceptance yet.
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { documentFieldNumberPicture, assertDocumentFieldNumberPicture, documentFieldNumberPictureItems } from '../src/features/document/model/document-field-number-picture.ts'
import { documentTocPageReference, documentTocPageReferenceResult } from '../src/features/document/toc/document-toc-instructions.ts'

test.each([
  [9, '000', '009'], [9, '#,#.00', ' 9.00'], [1106, '#,###', '1,106'], [12345678, '#,##0', '12,345,678'],
  [492, 'x#', '92'], [222492, 'x##', '492'], [111.492, 'x.00', '.49'], [.125, '0.00x', '0.125'],
  [9, "'Page '000", 'Page 009'], [9, '+0', '+9'], [9, '-0', ' 9'],
  [9, "0.00;'loss '0.00;'nothing'", '9.00'], [-9, "0.00;'loss '0.00;'nothing'", 'loss 9.00'], [0, "0.00;'loss '0.00;'nothing'", 'nothing'],
])('field picture %j / %j retains Word digits, literal sections and absent # spaces', (value, picture, expected) => {
  assert.equal(documentFieldNumberPicture(value, picture, 'en-US'), expected)
})
test('number pictures use the field language decimal/group separators and real numbered-item results', () => {
  assert.equal(documentFieldNumberPicture(1234, '#.##0,00', 'de-DE'), '1.234,00')
  const picture = "'Page '000' — Figure '`Figure`"
  assert.deepEqual(documentFieldNumberPictureItems(picture), ['Figure'])
  assert.equal(documentFieldNumberPicture(9, picture, 'en-US', name => name === 'Figure' ? '4' : undefined), 'Page 009 — Figure 4')
  assert.throws(() => documentFieldNumberPicture(9, picture, 'en-US', () => 'IV'))
  assert.throws(() => documentFieldNumberPicture(9, picture))
})
test.each(['', ' ', '0.0.0', '0;0;0;0', "'unclosed", '`missing', '0'.repeat(4097), '0.' + '0'.repeat(21), '0.0,0'])('malformed picture %j cannot replace a current field result', picture => {
  assert.throws(() => assertDocumentFieldNumberPicture(picture))
})
test('PAGEREF keeps ordered general/picture switches and relative physical pages across logical restarts', () => {
  const field = { instruction: 'PAGEREF "ActualHeading" \\* ROMAN \\# "\'Page \'000" \\* UPPER', language: 'en-US' }
  assert.equal(documentTocPageReference(field).numberPicture, "'Page '000")
  assert.equal(documentTocPageReferenceResult(field, 9), 'PAGE 009')
  const relative = { instruction: 'PAGEREF "ActualHeading" \\# "000" \\p', language: 'zh-CN' }
  assert.equal(documentTocPageReferenceResult(relative, 1, { pageIndex: 5, pageNumber: 1, position: 300 }, { pageIndex: 2, pageNumber: 1, position: 20 }), '第 001 页')
  assert.equal(documentTocPageReferenceResult(relative, 1, { pageIndex: 2, pageNumber: 1, position: 10 }, { pageIndex: 2, pageNumber: 1, position: 20 }), '上方')
  assert.throws(() => documentTocPageReferenceResult(relative, 1))
})
