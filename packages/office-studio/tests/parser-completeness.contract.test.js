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


test('native default vertical alignment is bottom while explicit center and top remain authored', () => {
  for (const [vertical, expected] of [[undefined, 'bottom'], [null, 'bottom'], ['bottom', 'bottom'], ['middle', 'middle'], ['center', 'middle'], ['top', 'top']]) {
    const raw = envelope(false)
    raw.payload.data.sheets[0].cells[0].style = { vertical }
    const result = normalizeOfficeEnvelope(validateEnvelope(raw))
    assert.equal(result.model.sheets[0].cells['0:0'].style.vertical, expected)
  }
})

test('styled blank cells keep their coordinates borders and null value through normalization', () => {
  const raw = envelope(false)
  raw.payload.data.sheets[0].cells.push({ row: 13, col: 11, dataType: 'blank', value: null, display: '',
    style: { border: { left: 'none', right: 'thin', top: 'thin', bottom: 'thin' }, font: { name: 'Arial', sizePt: 12, bold: true } } })
  const result = normalizeOfficeEnvelope(validateEnvelope(raw))
  const blank = result.model.sheets[0].cells['13:11']
  assert.equal(blank.value, null)
  assert.equal(blank.style.border.right, 'thin')
  assert.equal(blank.style.border.bottom, 'thin')
  assert.equal(blank.style.font.family, 'Arial')
  assert.equal(blank.style.font.size, 12)
  assert.equal(blank.style.font.bold, true)
})
