import { assert, test } from 'vitest'
import { computed, ref, toRaw } from 'vue'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { toExcelWorkbookView } from '../src/services/excelViewAdapter.ts'
import { createSheetViewModelReader } from '../src/components/spreadsheet/sheet-view-model-reader.ts'
import { setWorkbookFormulaClock, workbookFormulaClock } from '../src/features/formula/workbook-formula-clock.ts'
import { useSheetValidationFeedback } from '../src/components/spreadsheet/use-sheet-validation-feedback.ts'

function host() {
  const model = createBlankWorkbook(), sheet = model.sheets[0]!
  model.id = 'derived'; model.calculationMode = 'manual'
  sheet.cells['0:0'] = createCell(0, 0, 1)
  sheet.dataValidations = [{ id: 'integer', type: 'whole', operator: 'between', formula1: '1', formula2: '5',
    ranges: [{ startRow: 0, endRow: 0, startCol: 0, endCol: 0 }] }]
  const view = ref(toExcelWorkbookView(model)), revision = ref(0), region = ref('en-US')
  const read = createSheetViewModelReader(() => view.value, () => revision.value, () => region.value)
  return { view, revision, region, read, sheetId: sheet.id }
}

test('independent feature consumers borrow one model without tracking each cell property', () => {
  const h = host(), dependencies: PropertyKey[] = []
  const consumers = Array.from({ length: 6 }, () => computed(h.read, { onTrack: event => dependencies.push(event.key) }))
  const first = consumers[0]!.value
  for (const consumer of consumers) assert.equal(consumer.value, first)
  assert.ok(dependencies.every(key => key === 'value'))
  h.view.value.sheets[0]!.cells.A1!.value = '4'
  h.view.value.sheets[0]!.cells.A1!.rawValue = 4
  assert.equal(h.read(), first, 'cell writes alone must not build a second derived model')
  assert.equal(first.sheets[0]!.cells['0:0']!.value, 1)
  h.revision.value++
  const next = consumers[0]!.value
  assert.notEqual(next, first)
  assert.equal(next.sheets[0]!.cells['0:0']!.value, 4)
  assert.equal(first.sheets[0]!.cells['0:0']!.value, 1)
  for (const consumer of consumers) assert.equal(consumer.value, next)
})

test('replacement, locale and equal-id independent workbenches retain separate derivations', () => {
  const a = host(), b = host(), first = a.read()
  assert.notEqual(first, b.read())
  a.view.value = structuredClone(toRaw(a.view.value))
  const replacement = a.read()
  assert.notEqual(replacement, first)
  a.region.value = 'de-DE'
  assert.notEqual(a.read(), replacement)
  assert.equal(b.read().sheets[0]!.cells['0:0']!.value, 1)
})

test('the shared reader preserves the formula clock and permission changes invalidate feedback', () => {
  const h = host(), clock = { nowMs: 1_700_000_000_000, randomSeed: 123 }
  setWorkbookFormulaClock(toRaw(h.view.value), clock)
  assert.equal(workbookFormulaClock(h.read()), clock)
  const feedback = useSheetValidationFeedback(() => ({ model: h.view.value, sheetId: h.sheetId, userId: 'local-user',
    region: h.region.value, active: true, blocked: false }), h.read)
  h.view.value.sheets[0]!.cells.A1!.value = '8'; h.view.value.sheets[0]!.cells.A1!.rawValue = 8; h.revision.value++
  assert.equal(feedback.read([{ row: 0, column: 0 }]).get('A1')?.issues.length, 1)
  h.view.value.sheets[0]!.rangeProtectionRules = [{ id: 'private', permissionId: 'private', ownerUserId: 'peer', allowedUserIds: [],
    viewState: 'noOneElseCanView', editState: 'onlyMe', ranges: [{ startRow: 0, endRow: 0, startCol: 0, endCol: 0 }] }]
  h.revision.value++
  assert.equal(feedback.read([{ row: 0, column: 0 }]).size, 0)
})

test('switching sheets updates the model envelope and retains its content and formula clock', () => {
  const h = host(), clock = { nowMs: 1_700_000_000_000, randomSeed: 123 }
  delete h.view.value.id
  h.view.value.sheets.push({ ...structuredClone(toRaw(h.view.value.sheets[0]!)), id: 'other', name: 'Other' })
  setWorkbookFormulaClock(toRaw(h.view.value), clock)
  const first = h.read()
  assert.equal(first.id, 'standalone-workbook')
  h.view.value.activeSheetId = 'other'
  const next = h.read()
  assert.equal(next.activeSheetId, 'other')
  assert.equal(next.sheets, first.sheets)
  assert.equal(workbookFormulaClock(next), clock)
  assert.equal(h.read(), next)
  assert.equal(first.activeSheetId, h.sheetId)
})
