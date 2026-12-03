import assert from 'node:assert/strict'
import { test, vi } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FOffice } from '../src/api/facade.ts'
import { CalculationMode } from '../src/api/formula-public-contract.ts'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'

// Candidate publication contracts; sample-engine behavior has separate Rust/Worker contracts.
function fixture() {
  const model = createBlankWorkbook(), sheet = model.sheets[0]
  model.id = 'async-trend'; model.calculationMode = 'manual'; sheet.id = 'data'; sheet.name = 'Data'; model.activeSheetId = sheet.id
  sheet.cells = { '0:1': createCell(0, 1, 3), '0:2': createCell(0, 2, 8) }
  const studio = new OfficeStudio({ workbook: model, initialFormulaComputing: CalculationMode.NO_CALCULATION })
  const workbook = FOffice.newAPI(studio).getActiveWorkbook()
  return { studio, workbook, sheet: workbook.getActiveSheet() }
}
function gate() {
  let open
  const promise = new Promise(resolve => { open = resolve })
  return { promise, open: () => open() }
}
function samples(context, specs, status = 'ready') {
  const sources = [{ sheet: context.sheets[0], range: { startRow: 0, endRow: 0, startCol: 1, endCol: 2 } }]
  return { samples: new Map(specs.map(spec => [spec, { sourceStatus: status,
    diagnostic: status === 'ready' ? undefined : { reason: 'not-loaded', message: '来源尚未加载' },
    sources, samples: [3, 8], x: new Float64Array([0, 1]), indices: new Uint32Array([0, 1]), flags: new Uint8Array(2),
    extrema: { min: 3, max: 8 }, sampleCount: 2, numericCount: 2, pieTotal: null, dateAxis: false,
  }])), groups: new Map(), metrics: {} }
}
const request = { kind: 'insert', sourceRanges: ['B1:C1'], targetRanges: ['A1'], settings: { type: 'line' } }

test('async sources finish before a single edit, undo, redo and internal reopen', async () => {
  const { studio, workbook, sheet } = fixture(), entered = gate(), completion = gate()
  const prepare = vi.spyOn(studio.sparklineSamplesService, 'prepare').mockImplementation(async (context, _sheetId, specs, options) => {
    entered.open(); await completion.promise; options.assertCurrent(); return samples(context, specs)
  })
  try {
    const revision = studio.getWorkbookRevision(workbook.id), history = studio.editor.history.units[workbook.id].undo.length
    const editing = sheet.applySparklineMutationAsync(request)
    await entered.promise
    assert.equal(sheet.getSparkline('A1'), null)
    assert.equal(studio.getWorkbookRevision(workbook.id), revision)
    assert.equal(studio.editor.history.units[workbook.id].undo.length, history)
    completion.open(); assert.equal(await editing, true)
    assert.equal(studio.editor.history.units[workbook.id].undo.length, history + 1)
    assert.equal(sheet.getSparkline('A1').sourceRange, 'B1:C1')
    workbook.undo(); assert.equal(sheet.getSparkline('A1'), null)
    workbook.redo(); assert.equal(sheet.getSparkline('A1').sourceRange, 'B1:C1')
    const reopened = new OfficeStudio({ workbook: workbook.save(), initialFormulaComputing: CalculationMode.NO_CALCULATION })
    try { assert.equal(FOffice.newAPI(reopened).getActiveWorkbook().getActiveSheet().getSparkline('A1').sourceRange, 'B1:C1') }
    finally { reopened.dispose() }
  } finally { completion.open(); prepare.mockRestore(); studio.dispose() }
})

test('unavailable new sources reject their entire candidate without a history entry', async () => {
  const { studio, workbook, sheet } = fixture()
  const prepare = vi.spyOn(studio.sparklineSamplesService, 'prepare').mockImplementation(async (context, _sheetId, specs) => samples(context, specs, 'unresolved'))
  try {
    const before = JSON.stringify(workbook.save()), history = studio.editor.history.units[workbook.id].undo.length
    await assert.rejects(sheet.applySparklineMutationAsync(request), /来源尚未加载/)
    assert.equal(JSON.stringify(workbook.save()), before)
    assert.equal(studio.editor.history.units[workbook.id].undo.length, history)
  } finally { prepare.mockRestore(); studio.dispose() }
})

test('cancellation during source preparation cannot publish a partial sparkline', async () => {
  const { studio, workbook, sheet } = fixture(), entered = gate(), completion = gate(), controller = new AbortController()
  const prepare = vi.spyOn(studio.sparklineSamplesService, 'prepare').mockImplementation(async (context, _sheetId, specs, options) => {
    entered.open(); await completion.promise; options.assertCurrent(); return samples(context, specs)
  })
  try {
    const editing = sheet.applySparklineMutationAsync(request, { signal: controller.signal })
    await entered.promise; controller.abort(); completion.open()
    await assert.rejects(editing, error => error.code === 'COMPUTE_CANCELLED')
    assert.equal(sheet.getSparkline('A1'), null)
    assert.equal(studio.editor.history.units[workbook.id].undo.length, 0)
  } finally { completion.open(); prepare.mockRestore(); studio.dispose() }
})

test('a loaded source permission change invalidates an in-flight authoring owner', async () => {
  const { studio, sheet } = fixture(), entered = gate(), completion = gate()
  const external = createBlankWorkbook(); external.id = 'other'; studio.createWorkbook(external, false)
  const prepare = vi.spyOn(studio.sparklineSamplesService, 'prepare').mockImplementation(async (context, _sheetId, specs, options) => {
    entered.open(); await completion.promise; options.assertCurrent(); return samples(context, specs)
  })
  try {
    const editing = sheet.applySparklineMutationAsync(request)
    await entered.promise; studio.setWorkbookProtectionPermissions('other', { createProtect: false }); completion.open()
    await assert.rejects(editing, error => error.code === 'COMPUTE_STALE_RESULT')
    assert.equal(sheet.getSparkline('A1'), null)
  } finally { completion.open(); prepare.mockRestore(); studio.dispose() }
})
