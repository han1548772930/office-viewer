import assert from 'node:assert/strict'
import { afterAll, beforeAll, test } from 'vitest'
import { createServer } from 'vite'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { MAX_ITERATION_COUNT, normalizeWorkbookCalculationSettings } from '../src/domain/workbook-calculation.ts'
import { validateFormulaCalculationDraft } from '../src/features/formula/formula-calculation-options.ts'
import { createFormulaRecalculationSession, recalculateWorkbookFormulas } from '../src/features/formula/formula-engine.ts'
import { formulaStronglyConnectedGroups } from '../src/features/formula/formula-iteration.ts'
import { applyExcelWorkbookView, toExcelWorkbookView } from '../src/services/excelViewAdapter.ts'

const settings = { iterativeCalculation: true, maxIterations: 3, maxChange: 0.001 }
function model(formulas, calculationSettings = settings) {
  const workbook = createBlankWorkbook()
  workbook.calculationSettings = calculationSettings
  const sheet = workbook.sheets[0]
  for (const [column, [formula, cache]] of formulas.entries()) {
    const cell = { ...createCell(0, column, cache), formula, dataType: 'formula', cachedDataType: cache == null ? undefined : 'number' }
    sheet.cells[cell.id] = cell
  }
  return workbook
}
const values = workbook => Object.values(workbook.sheets[0].cells).map(cell => cell.value)

test('the calculation form validates draft text and retains the previous limits when disabled', () => {
  for (const text of ['', ' ', '0', '-1', '1.5', `${MAX_ITERATION_COUNT + 1}`, 'Infinity', 'abc']) {
    assert.equal(validateFormulaCalculationDraft({ enabled: true, count: text, change: '0.01' }, settings).invalidCount, true, text)
  }
  for (const text of ['', ' ', '0', '-1', 'Infinity', 'abc']) {
    assert.equal(validateFormulaCalculationDraft({ enabled: true, count: '10', change: text }, settings).invalidChange, true, text)
  }
  assert.deepEqual(validateFormulaCalculationDraft({ enabled: true, count: `${MAX_ITERATION_COUNT}`, change: '1e-6' }, settings).settings,
    { iterativeCalculation: true, maxIterations: MAX_ITERATION_COUNT, maxChange: 0.000001 })
  assert.deepEqual(validateFormulaCalculationDraft({ enabled: false, count: 'invalid', change: '' }, settings).settings,
    { ...settings, iterativeCalculation: false })
})

test('the editor view transfers iteration settings and restores older view data against the current model', () => {
  const workbook = model([])
  const view = toExcelWorkbookView(workbook)
  assert.deepEqual(view.calculationSettings, settings)
  assert.notEqual(view.calculationSettings, workbook.calculationSettings)
  assert.deepEqual(applyExcelWorkbookView(view, createBlankWorkbook()).calculationSettings, settings)
  delete view.calculationSettings
  assert.deepEqual(applyExcelWorkbookView(view, workbook).calculationSettings, settings)
})

test('disabled cycles preserve typed caches and downstream formulas use those values', () => {
  const input = model([['=B1+1', 7], ['=A1+1', 9], ['=A1+B1', null]], { ...settings, iterativeCalculation: false })
  const result = recalculateWorkbookFormulas(input)
  assert.deepEqual(values(result.workbook), [7, 9, 16])
  assert.deepEqual(values(input), [7, 9, null])
  const cycles = result.diagnostics.filter(item => item.code === 'FORMULA_CIRCULAR_CACHE_PRESERVED')
  assert.deepEqual(cycles.map(item => item.iterations), [0, 0])
  assert.equal(cycles[0].groupId, cycles[1].groupId)
})

test('a precedent cycle is processed before the dependent cycle within the same calculation', () => {
  const edges = new Map([['dependent', new Set(['precedent', 'dependent'])], ['precedent', new Set(['precedent'])]])
  assert.deepEqual(formulaStronglyConnectedGroups(edges), [['precedent'], ['dependent']])

  const input = model([['=A1+B1', 0], ['=B1+1', 0], ['=A1+B1', null]])
  const session = createFormulaRecalculationSession(input)
  let done = false
  for (let index = 0; index < 25 && !done; index++) done = session.step(1)
  assert.ok(done, 'cycles and dependent formulas complete under a one-cell step budget')
  const result = session.finish()
  assert.deepEqual(values(result.workbook), [9, 3, 12])
  assert.equal(result.diagnostics.filter(item => item.code === 'FORMULA_ITERATION_LIMIT').length, 2)
  assert.equal(result.recalculatedCells.length, 3)
})

test('the scalar maximum change limits only numeric convergence and the formula remains editable', () => {
  const input = model([['=(A1+1)/2', 0]], { ...settings, maxIterations: 100 })
  const result = recalculateWorkbookFormulas(input)
  assert.deepEqual(values(result.workbook), [1023 / 1024])
  assert.deepEqual(result.diagnostics.map(item => [item.code, item.iterations, item.converged]), [['FORMULA_ITERATION_CONVERGED', 10, true]])
  result.workbook.sheets[0].cells['0:0'].formula = '=1'
  assert.deepEqual(recalculateWorkbookFormulas(result.workbook).diagnostics, [])
})

let server, sdk, commands, bindWorkbookCommandGuard
beforeAll(async () => {
  server = await createServer({ server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' })
  sdk = await server.ssrLoadModule('/packages/office-studio/src/index.ts')
  commands = await server.ssrLoadModule('/packages/office-studio/src/api/sheet-function-commands.ts')
  const guards = await server.ssrLoadModule('/packages/office-studio/src/api/workbook-command-guards.ts')
  bindWorkbookCommandGuard = guards.bindWorkbookCommandGuard
})
afterAll(async () => { await server?.close() })

test('the operation opens the current owner in read-only context without writing workbook history', t => {
  const studio = new sdk.OfficeStudio({ workbook: model([]), sheetTextMeasure: text => text.length * 8 })
  t.onTestFinished(() => studio.dispose())
  const { SHEET_CALCULATION_OPTIONS_OPERATION: command, registerSheetFunctionEditor } = commands
  let opened = 0
  assert.equal(studio.executeCommandSync(command), false)
  const id = studio.activeWorkbookId
  const owner = registerSheetFunctionEditor(studio, id, { canInsert: () => false, open: () => false,
    openCalculationOptions: () => { opened++; return true }, release: () => {} })
  const before = studio.editor.history.captureSavepoint(id)
  assert.equal(studio.executeCommandSync(command, { unitId: 'different-book' }), false)
  assert.equal(studio.executeCommandSync(command, { unitId: id }), true)
  assert.equal(opened, 1)
  assert.deepEqual(studio.editor.history.captureSavepoint(id), before)
  owner.dispose()
  assert.equal(studio.executeCommandSync(command, { unitId: id }), false)
})

test('one settings command supports undo, redo, save and reopening without changing manual calculation mode', t => {
  const studio = new sdk.OfficeStudio({ sheetTextMeasure: text => text.length * 8 })
  t.onTestFinished(() => studio.dispose())
  const api = sdk.FOffice.newAPI(studio), workbook = api.getActiveWorkbook()
  workbook.setCalculationMode('manual')
  const history = studio.editor.history.units[workbook.getId()].undo.length
  assert.equal(workbook.setCalculationSettings(settings), true)
  assert.equal(workbook.setCalculationSettings(settings), true)
  assert.equal(studio.editor.history.units[workbook.getId()].undo.length, history + 1)
  assert.deepEqual(workbook.getCalculationSettings(), settings)
  assert.equal(workbook.getCalculationMode(), 'manual')
  workbook.undo()
  assert.deepEqual(workbook.getCalculationSettings(), normalizeWorkbookCalculationSettings())
  workbook.redo()
  const restored = api.createWorkbook({ ...workbook.save(), id: 'iterative-reopened' })
  assert.deepEqual(restored.getCalculationSettings(), settings)
  assert.equal(restored.getCalculationMode(), 'manual')
})

test('a before-command edit invalidates the options draft without removing the intervening edit', t => {
  const studio = new sdk.OfficeStudio({ sheetTextMeasure: text => text.length * 8 })
  t.onTestFinished(() => studio.dispose())
  const workbook = sdk.FOffice.newAPI(studio).getActiveWorkbook(), sheet = workbook.getActiveSheet()
  const unitId = workbook.getId(), revision = studio.getWorkbookRevision(unitId), command = 'sheet.command.set-workbook-calculation-settings'
  const subscription = studio.events.addEvent('BeforeCommandExecute', event => {
    if (event.id === command) sheet.getRange('A1').setValue('Intervening edit')
  })
  t.onTestFinished(() => subscription.dispose())
  const input = bindWorkbookCommandGuard({ unitId, settings }, () => {
    if (studio.getWorkbookRevision(unitId) !== revision) throw new Error('Stale calculation draft')
  })
  assert.throws(() => studio.executeCommandSync(command, input), /Stale calculation draft/)
  assert.deepEqual(workbook.getCalculationSettings(), normalizeWorkbookCalculationSettings())
  assert.equal(sheet.getRange('A1').getValue(), 'Intervening edit')
})
