import assert from 'node:assert/strict'
import { test } from 'vitest'
import { validateEnvelope } from '../src/parser/validation.ts'
import { normalizeOfficeEnvelope } from '../src/parser/normalizer.ts'
import { serializeParserError } from '../src/parser/errors.ts'

// Drafts only; runtime verification follows the full implementation stage.
function envelope(textTruncated) {
  return {
    schemaVersion: 1, parserVersion: 'test', format: 'xlsx', fileName: 'text.xlsx', size: 100,
    model: 'spreadsheet', payload: { modelType: 'spreadsheet', data: {
      textTruncated, sheets: [{ name: 'Data', cells: [{ row: 0, col: 0, dataType: 'string', value: '字形 😀', display: '字形 😀' }] }],
    } }, diagnostics: { warnings: [], errors: [], stats: {}, capabilities: [] },
  }
}

test('partial text cannot pass the Worker envelope boundary as an editable success', () => {
  for (const format of ['xlsx', 'xls', 'xlsb', 'ods']) {
    const raw = { ...envelope(true), format }
    assert.throws(() => normalizeOfficeEnvelope(validateEnvelope(raw)), error => {
      assert.equal(serializeParserError(error).code, 'WORKBOOK_TEXT_LIMIT')
      return true
    })
  }
})

test('complete text still reaches the real normalizer without changing author values', () => {
  const result = normalizeOfficeEnvelope(validateEnvelope(envelope(false)))
  assert.equal(result.model.sheets[0].cells['0:0'].value, '字形 😀')
})
