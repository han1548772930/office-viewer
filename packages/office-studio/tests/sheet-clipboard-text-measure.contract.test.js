import assert from 'node:assert/strict'
import { test } from 'vitest'
import { measureSheetClipboardText } from '../src/features/sheet-workbench/sheet-clipboard-text-measure.ts'
import { parseSheetClipboardText } from '../src/features/sheet-workbench/sheet-clipboard-content.ts'

// Implementation drafts. Real external clipboard and browser cancellation remain in unified validation.
const idle = async () => {}
for (const [label, text, rows, columns] of [
  ['one value', 'value', 1, 1], ['tabs', 'a\tb\tc', 1, 3], ['quoted newline', '"a\nb"\tc', 1, 2],
  ['escaped quote', '"a""b"\tc', 1, 2], ['CRLF', 'a\tb\r\nc\td', 2, 2], ['quoted CRLF', '"a\r\nb"\tc\r\n', 1, 2],
  ['trailing delimiter', 'a\nb\n', 2, 1], ['empty record', '\n', 1, 1], ['empty quoted field', '""', 1, 1],
  ['trailing tab', 'a\t', 1, 2], ['ragged rows', 'a\tb\tc\nd', 2, 3], ['empty quoted record', '""\r\n""', 2, 1],
]) test(`TSV ${label} geometry matches the canonical parser`, async () => {
  const measured = await measureSheetClipboardText(text, () => {}, idle), parsed = parseSheetClipboardText(text)
  assert.deepEqual(measured, { rows, columns }); assert.equal(parsed.rows.length, rows); assert.equal(parsed.columns.length, columns)
})

test('empty external text has no clipboard snapshot', async () => {
  assert.equal(await measureSheetClipboardText('', () => {}, idle), undefined); assert.equal(parseSheetClipboardText(''), undefined)
})
for (const text of ['"open', '"closed"suffix']) test(`invalid quoted TSV is rejected by both preparation and parsing: ${text}`, async () => {
  await assert.rejects(() => measureSheetClipboardText(text, () => {}, idle), TypeError)
  assert.throws(() => parseSheetClipboardText(text), TypeError)
})
test('geometry preparation yields and honors cancellation before retaining any author cells', async () => {
  let checks = 0, yields = 0
  await assert.rejects(() => measureSheetClipboardText('a'.repeat(40_000), () => {
    if (++checks > 3) throw Object.assign(new Error('cancelled'), { code: 'COMPUTE_CANCELLED' })
  }, async () => { yields++ }), error => error.code === 'COMPUTE_CANCELLED')
  assert.equal(yields, 2)
})
test('worksheet column overflow fails before candidate materialization', async () => {
  await assert.rejects(() => measureSheetClipboardText('\t'.repeat(16_384), () => {}, idle), RangeError)
})
