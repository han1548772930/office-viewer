import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createSheetTextDecoder, detectSheetTextEncoding } from '../src/features/sheet-workbench/sheet-text-decoder.ts'
import { sheetTextImportEncodings } from '../src/features/sheet-workbench/sheet-text-encoding-catalog.ts'

// Drafts for the deferred verification phase; fixtures use known code points,
// not the generated tables as their expected output.
test('Office OEM, ISO and East Asian pages decode their actual characters', () => {
  for (const [name, bytes, expected] of [
    ['IBM437', [0x82], 'é'], ['850', [0x9b], 'ø'], ['cp866', [0x80], 'А'],
    ['ISO-8859-1', [0x80], '\u0080'], ['windows-1252', [0x80], '€'],
    ['ISO-8859-9', [0xd0], 'Ğ'], ['Shift_JIS', [0x82, 0xa0], 'あ'],
    ['EUC-JP', [0xa4, 0xa2], 'あ'], ['GB2312', [0xd6, 0xd0], '中'],
    ['Big5', [0xa4, 0xa4], '中'], ['KS_C_5601-1987', [0xb0, 0xa1], '가'],
  ]) assert.equal(createSheetTextDecoder(name).decode(new Uint8Array(bytes)), expected, name)
  assert.throws(() => createSheetTextDecoder('windows-1252').decode(new Uint8Array([0x81])), /无效/)
})

test('every catalog selection has a decoder and EUC-JP is distinct from Big5', () => {
  for (const entry of sheetTextImportEncodings) if (entry.value !== 'auto') createSheetTextDecoder(entry.value)
  assert.equal(createSheetTextDecoder('51932').decode(new Uint8Array([0xa4, 0xa2])), 'あ')
  assert.equal(createSheetTextDecoder('950').decode(new Uint8Array([0xa4, 0xa4])), '中')
})

test('UTF-32 BOM detection precedes UTF-16 and split scalars retain their full value', () => {
  for (const [name, bytes] of [
    ['utf-32le', [0xff, 0xfe, 0, 0, 0x2d, 0x4e, 0, 0, 0, 0xf6, 1, 0]],
    ['utf-32be', [0, 0, 0xfe, 0xff, 0, 0, 0x4e, 0x2d, 0, 1, 0xf6, 0]],
  ]) {
    assert.equal(detectSheetTextEncoding(new Uint8Array(bytes)), name)
    for (let split = 0; split <= bytes.length; split++) {
      const decoder = createSheetTextDecoder(name)
      assert.equal(decoder.decode(new Uint8Array(bytes.slice(0, split)), { stream: true }) + decoder.decode(new Uint8Array(bytes.slice(split))), '中😀')
    }
  }
  for (const bytes of [[0], [0, 0xd8, 0, 0], [0, 0, 0x11, 0]]) {
    assert.throws(() => createSheetTextDecoder('utf-32le').decode(new Uint8Array(bytes)), /无效/)
  }
})

test('UTF-7 handles shifted non-BMP text and literal plus across every boundary', () => {
  const bytes = new TextEncoder().encode('+Ti0-,+-,+2D3eAA-')
  for (let split = 0; split <= bytes.length; split++) {
    const decoder = createSheetTextDecoder('utf-7')
    assert.equal(decoder.decode(bytes.subarray(0, split), { stream: true }) + decoder.decode(bytes.subarray(split)), '中,+,😀')
  }
  assert.equal(createSheetTextDecoder('65000').decode(new TextEncoder().encode('+Ti0')), '中')
  for (const text of ['+', '+A-', '+Ti1-', '+2AA-', '+3AA-']) {
    assert.throws(() => createSheetTextDecoder('utf-7').decode(new TextEncoder().encode(text)), /无效/)
  }
})
