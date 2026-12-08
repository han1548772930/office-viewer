import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createRenderer, h, nextTick, shallowReactive, shallowRef } from 'vue'
import { createSheetViewModelReader } from '../src/components/spreadsheet/sheet-view-model-reader.ts'
import { createSparklineSamplesHostReader } from '../src/api/sparkline-samples-context.ts'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { CalculationMode } from '../src/api/formula-public-contract.ts'
import { useSheetSparklineSamples } from '../src/components/spreadsheet/use-sheet-sparkline-samples.ts'
import { ComputeError } from '../src/compute/errors.ts'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { toExcelWorkbookView } from '../src/services/excelViewAdapter.ts'
import { createSheetRangeProtectionRule } from '../src/features/sheet-protection/range-protection.ts'

// Draft contracts; execution belongs to the unified validation phase.
const range = { startRow: 0, endRow: 0, startCol: 0, endCol: 0 }
function sample(id = 'host') {
  const model = createBlankWorkbook(), sheet = model.sheets[0]
  model.id = id; model.name = `${id}.xlsx`; model.calculationMode = 'manual'; sheet.id = 'data'; sheet.name = 'Data'; model.activeSheetId = sheet.id
  sheet.cells = { '0:0': createCell(0, 0, 2) }
  model.metadata = { definedNames: [{ name: 'Trend', formula: 'OFFSET(Data!$A$1,0,0,1,1)' }], fileName: `${id}.xlsx` }
  model.tables = [{ id: 'input', name: 'Input', sheetId: sheet.id, range: { ...range, endRow: 2 }, showHeaderRow: true,
    columns: [{ id: 'amount', name: 'Amount' }] }]
  return model
}
function studio() { return new OfficeStudio({ workbook: sample(), initialFormulaComputing: CalculationMode.NO_CALCULATION, currentUserId: 'reader' }) }

test('standalone hosts retain complete name, table and formula metadata without publishing author data', () => {
  const model = sample(), view = toExcelWorkbookView(model), before = JSON.stringify(view), reader = createSparklineSamplesHostReader()
  const host = reader({ view, userId: 'reader' })
  assert.deepEqual(host.context.metadata, model.metadata); assert.deepEqual(host.context.tables, model.tables)
  assert.deepEqual(host.context.formulaWorkbook.metadata, model.metadata)
  assert.equal(host.context.sheets, view.sheets); assert.equal(host.canReadSource(view.sheets[0], range), true)
  assert.equal(JSON.stringify(view), before)
  assert.equal(reader({ view, userId: 'reader' }).context.formulaWorkbook, host.context.formulaWorkbook)
})

test('a standalone in-place edit rebuilds the formula projection for its new revision', () => {
  const view = toExcelWorkbookView(sample()), reader = createSparklineSamplesHostReader()
  let revision = 0
  const first = reader({ view, userId: 'reader', modelRevision: revision, current: () => revision === 0 })
  Object.assign(view.sheets[0].cells.A1, { value: '9', rawValue: 9, displayValue: '9' })
  view.metadata.definedNames[0].formula = 'OFFSET(Data!$A$1,0,0,2,1)'
  revision++
  const next = reader({ view, userId: 'reader', modelRevision: revision })
  assert.notEqual(next.context.formulaWorkbook, first.context.formulaWorkbook)
  assert.equal(next.context.formulaWorkbook.sheets[0].cells['0:0'].value, 9)
  assert.equal(next.context.formulaWorkbook.metadata.definedNames[0].formula, view.metadata.definedNames[0].formula)
  assert.throws(() => first.assertCurrent(), error => error.code === 'COMPUTE_STALE_RESULT')
  assert.equal(reader({ view, userId: 'reader', modelRevision: revision }).context.formulaWorkbook, next.context.formulaWorkbook)
})

test('a shared standalone derivation preserves missing-id sources, revisions and permission boundaries', () => {
  const view = toExcelWorkbookView(sample()), reader = createSparklineSamplesHostReader(), revision = shallowRef(0)
  delete view.id
  const readStandaloneModel = createSheetViewModelReader(() => view, () => revision.value, () => 'en-US')
  const capture = () => {
    const version = revision.value
    return reader({ view, userId: 'reader', modelRevision: version, readStandaloneModel, current: () => revision.value === version })
  }
  const first = capture()
  assert.equal(first.context.formulaWorkbook, readStandaloneModel())
  assert.equal(first.context.formulaWorkbook.id, first.documentId)
  assert.equal(first.canReadSource(view.sheets[0], range), true)
  view.sheets[0].rangeProtectionRules = [createSheetRangeProtectionRule({ id: 'private', permissionId: 'private',
    viewState: 'noOneElseCanView', editState: 'onlyMe' }, [range], 'owner')]
  Object.assign(view.sheets[0].cells.A1, { value: '7', rawValue: 7 }); revision.value++
  const next = capture()
  assert.equal(next.context.formulaWorkbook, readStandaloneModel())
  assert.equal(next.context.formulaWorkbook.sheets[0].cells['0:0'].value, 7)
  assert.equal(first.context.formulaWorkbook.sheets[0].cells['0:0'].value, 2)
  assert.equal(next.canReadSource(view.sheets[0], range), false)
  assert.throws(() => first.assertCurrent(), error => error.code === 'COMPUTE_STALE_RESULT')
})

test('explicitly loaded external sources retain native aliases and their own sheet permission scopes', () => {
  const api = studio()
  try {
    const external = sample('external'), source = external.sheets[0]
    source.mergedRanges = [{ ...range, endCol: 1 }]
    source.rangeProtectionRules = [createSheetRangeProtectionRule({ id: 'private', permissionId: 'private', viewState: 'noOneElseCanView', editState: 'onlyMe' },
      [{ ...range, startCol: 1, endCol: 1 }], 'owner')]
    api.createWorkbook(external, false)
    const host = createSparklineSamplesHostReader()({ studio: api, view: toExcelWorkbookView(api.getWorkbookModel('host')), userId: api.currentUserId })
    const book = host.context.externalWorkbooks.find(book => book.unitId === 'external')
    assert.ok(book.aliases.includes('external.xlsx')); assert.equal(book.formulaWorkbook, api.getWorkbookModel('external'))
    assert.equal(host.canReadSource(book.sheets[0], range, book.unitId), false)
    assert.equal(host.canReadSource(host.context.sheets[0], range), true)
    assert.equal(host.canReadSource(book.sheets[0], range, 'unloaded'), false)
  } finally { api.dispose() }
})

test('registered source guards are checked again after preparation and host closure is rejected', () => {
  const api = studio(), view = toExcelWorkbookView(api.getWorkbookModel('host'))
  let allowed = true
  const guard = api.registerContentReadGuard('host', () => { if (!allowed) throw new Error('service read denied') })
  const host = createSparklineSamplesHostReader()({ studio: api, view, userId: api.currentUserId })
  assert.equal(host.canReadSource(view.sheets[0], range), true)
  allowed = false; assert.throws(() => host.canReadSource(view.sheets[0], range), /service read denied/)
  allowed = true; guard.dispose(); api.dispose()
  assert.throws(() => host.assertCurrent(), error => error.code === 'COMPUTE_STALE_RESULT')
})

test('external owner, history, permissions and function generation invalidate a captured render host', () => {
  const api = studio(), reader = createSparklineSamplesHostReader()
  const capture = () => reader({ studio: api, view: toExcelWorkbookView(api.getWorkbookModel('host')), userId: api.currentUserId })
  try {
    const first = capture(); api.createWorkbook(sample('external'), false)
    assert.throws(() => first.assertCurrent(), error => error.code === 'COMPUTE_STALE_RESULT')
    const history = capture(); api.editor.history.clear('external')
    assert.throws(() => history.assertCurrent(), error => error.code === 'COMPUTE_STALE_RESULT')
    const protection = capture(); api.setWorkbookProtectionPermissions('external', { createProtect: false })
    assert.throws(() => protection.assertCurrent(), error => error.code === 'COMPUTE_STALE_RESULT')
    const functions = capture(), generation = api.getFormulaCustomFunctionGeneration()
    const registration = api.registerFormulaFunction('HOSTTREND', value => value)
    assert.ok(api.getFormulaCustomFunctionGeneration() > generation)
    assert.throws(() => functions.assertCurrent(), error => error.code === 'COMPUTE_STALE_RESULT'); registration.dispose()
  } finally { api.dispose() }
})

function mountCanvasSamples(t) {
  const initial = toExcelWorkbookView(sample()), calls = [], permission = shallowRef(0)
  const guardFor = sheet => current => {
    if (current !== sheet) throw new ComputeError('COMPUTE_STALE_RESULT', 'Worksheet and guard belong to different views')
  }
  const props = shallowReactive({ sheet: initial.sheets[0], workbook: initial, guard: guardFor(initial.sheets[0]) })
  const service = { async prepare(workbook, sheetId, specs, options) {
    options.assertCurrent()
    calls.push({ workbook, sheetId, signal: options.signal })
    return { samples: new Map(specs.map(spec => [spec, { sourceStatus: 'ready', sources: [] }])) }
  } }
  let samples
  const canvas = { props: ['sheet', 'workbook', 'guard'], setup(current) {
    samples = useSheetSparklineSamples({ workbook: () => current.workbook, sheet: () => current.sheet, service: () => service,
      documentId: () => 'host', modelRevision: () => 1, historyGeneration: () => 1, permissionGeneration: () => permission.value,
      userId: () => 'reader', assertCurrent: () => current.guard(current.sheet), canReadSource: () => true })
    return () => null
  } }
  const root = {}
  const renderer = createRenderer({ createComment: () => ({}), insert() {}, remove() {}, parentNode: () => root, nextSibling: () => null })
  const app = renderer.createApp({ setup: () => () => h(canvas, { sheet: props.sheet, workbook: props.workbook, guard: props.guard }) })
  app.mount(root)
  t.onTestFinished(() => app.unmount())
  return { samples, calls, changePermissions: () => { permission.value++ }, showSparkline() {
    const workbook = toExcelWorkbookView(sample()), sheet = workbook.sheets[0]
    sheet.cells.A1.sparkline = { type: 'line', sourceRange: 'A1:A3' }
    // The owner guard is published after the new worksheet and formula view.
    Object.assign(props, { sheet, workbook, guard: guardFor(sheet) })
    return workbook
  } }
}

test('Canvas publishes prepared samples once after worksheet and source guard props update together', async t => {
  const fixture = mountCanvasSamples(t)
  await fixture.samples.ensurePrepared()
  const workbook = fixture.showSparkline()
  await nextTick()
  await fixture.samples.ensurePrepared()
  assert.equal(fixture.calls.length, 1)
  assert.equal(fixture.calls[0].workbook, workbook)
  assert.equal(fixture.calls[0].sheetId, 'data')
  assert.equal(fixture.samples.error.value, '')
})

test('a replaced owner rejects a screenshot waiting on a queued preparation before the Worker starts', async t => {
  const fixture = mountCanvasSamples(t)
  fixture.showSparkline()
  await nextTick()
  await fixture.samples.ensurePrepared()
  const previous = fixture.calls[0].signal
  fixture.changePermissions()
  const old = assert.rejects(fixture.samples.ensurePrepared(), error => error.code === 'COMPUTE_STALE_RESULT')
  fixture.changePermissions()
  assert.equal(previous.aborted, true)
  await old
  await fixture.samples.ensurePrepared()
  assert.equal(fixture.calls.length, 2)
  assert.equal(fixture.calls[1].signal.aborted, false)
})
