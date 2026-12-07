import assert from 'node:assert/strict'
import { afterAll, beforeAll, test } from 'vitest'
import { createServer } from 'vite'

// Workbench/command integration drafts, intentionally not run during implementation.
let vite, sdk, vue, useSheetTextToColumns, planAsync
beforeAll(async () => {
  vite = await createServer({ server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' })
  sdk = await vite.ssrLoadModule('/packages/office-studio/src/index.ts')
  vue = await import('vue')
  ;({ useSheetTextToColumns } = await vite.ssrLoadModule('/packages/office-studio/src/components/spreadsheet/use-sheet-text-to-columns.ts'))
  ;({ planSheetTextToColumnsAsync: planAsync } = await vite.ssrLoadModule('/packages/office-studio/src/features/sheet-workbench/sheet-text-to-columns-async.ts'))
}, 120_000)
afterAll(async () => { await vite?.close() })
const range = { startRow: 0, endRow: 1, startCol: 0, endCol: 0 }
function host(t) {
  const model = sdk.createBlankWorkbook(); model.calculationMode = 'manual'
  const sheet = model.sheets[0]
  sheet.cells['0:0'] = sdk.createCell(0, 0, '"north,west",east')
  sheet.cells['1:0'] = sdk.createCell(1, 0, 'a,b'); sheet.cells['0:1'] = sdk.createCell(0, 1, 'neighbor')
  const studio = new sdk.OfficeStudio({ workbook: model }), book = sdk.FOffice.newAPI(studio).getActiveWorkbook()
  const state = vue.shallowReactive({ studio, unitId: book.getId(), sheetId: sheet.id, userId: studio.currentUserId,
    active: true, blocked: false, ranges: [{ ...range }] })
  const scope = vue.effectScope(), messages = [], refreshed = []
  let focusCount = 0
  const controller = scope.run(() => useSheetTextToColumns({ state: () => state,
    refresh: (_studio, unitId, current) => { if (current()) refreshed.push(unitId) },
    focus: () => focusCount++, notify: message => messages.push(message) }))
  t.onTestFinished(() => { controller.close(false); scope.stop(); studio.dispose() })
  return { studio, book, state, controller, messages, refreshed, focusCount: () => focusCount,
    depth: () => studio.editor.history.units[book.getId()]?.undo.length ?? 0 }
}

test('preview and overwrite confirmation keep the source unchanged until one accepted commit', async t => {
  const h = host(t), settings = { delimiter: 2, textQualifier: '"' }
  assert.equal(h.controller.open(), true); assert.equal(h.controller.request.value.samples.length, 2)
  await h.controller.submit(settings, false)
  assert.equal(h.controller.overwriteCount.value, 1); assert.equal(h.depth(), 0)
  assert.equal(h.book.getActiveSheet().getRange('B1').getValue(), 'neighbor')
  await h.controller.submit(settings, true); await vue.nextTick()
  assert.equal(h.controller.request.value === undefined, true, 'the retired editor must close'); assert.equal(h.depth(), 1)
  assert.equal(h.book.getActiveSheet().getRange('A1').getValue(), 'north,west')
  assert.equal(h.book.getActiveSheet().getRange('B1').getValue(), 'east')
  assert.equal(h.refreshed.length, 1); assert.equal(h.focusCount(), 1); assert.deepEqual(h.messages, [])
})

test('dialog cancellation and owner retirement preserve data and do not restore stale focus', async t => {
  const h = host(t)
  h.controller.open(); h.controller.close(false)
  assert.equal(h.depth(), 0); assert.equal(h.book.getActiveSheet().getRange('B1').getValue(), 'neighbor')
  h.controller.open(); h.state.active = false; await vue.nextTick()
  assert.equal(h.controller.request.value === undefined, true, 'the retired editor must close'); assert.equal(h.focusCount(), 0)
  h.state.active = true; await vue.nextTick(); h.controller.open()
  h.book.getActiveSheet().getRange('D1').setValue('new revision'); await vue.nextTick()
  assert.equal(h.controller.request.value === undefined, true, 'the retired editor must close')
  assert.equal(h.book.getActiveSheet().getRange('A1').getValue(), '"north,west",east')
})

test('input and multi-column selections cannot open the text wizard', t => {
  const h = host(t)
  h.state.blocked = true; assert.equal(h.controller.open(), false)
  h.state.blocked = false; h.state.ranges = [{ ...range, endCol: 1 }]
  assert.equal(h.controller.open(), false); assert.equal(h.depth(), 0)
})

test('large planning preserves source row mapping, numeric settings and Worker request identity', async () => {
  const sheet = sdk.createBlankWorkbook().sheets[0], source = `${'x'.repeat(5000)};1.234,5`
  sheet.cells['5:2'] = sdk.createCell(5, 2, source)
  let submitted
  const client = { memoryBudgetBytes: 256 * 1024 * 1024, submit: (task, context) => {
    submitted = { task, context }
    const units = [...'x'.repeat(5000), ...'1.234,5'].map(character => character.charCodeAt(0))
    return { promise: Promise.resolve({ documentId: 'book', modelRevision: 7,
      output: { kind: 'textToColumns', text: new Uint32Array(units), fields: new Uint32Array([0, 5000, units.length]), rows: new Uint32Array([0, 2]) } }) }
  } }
  const plan = await planAsync(sheet, { startRow: 5, endRow: 5, startCol: 2, endCol: 2 },
    { delimiter: 4, detectNumbers: true, decimalSeparator: ',', groupSeparator: '.' }, { unitId: 'book', revision: 7, client, access: {} })
  assert.equal(submitted.context.ownership, 'transfer'); assert.equal(submitted.context.modelRevision, 7)
  assert.equal(plan.rows[0].row, 5); assert.equal(plan.rows[0].values[1].value, 1234.5)
  assert.equal(sheet.cells['5:2'].value, source)
})

test('large planning rejects cancellation and revision changes after the Worker returns', async () => {
  for (const cancel of [true, false]) {
    const sheet = sdk.createBlankWorkbook().sheets[0], abort = new AbortController()
    sheet.cells['0:0'] = sdk.createCell(0, 0, 'x'.repeat(5000))
    let stale = false
    const client = { memoryBudgetBytes: 256 * 1024 * 1024, submit: () => {
      if (cancel) abort.abort(); else stale = true
      return { promise: Promise.resolve({ documentId: 'book', modelRevision: 1, output: { kind: 'textToColumns' } }) }
    } }
    await assert.rejects(() => planAsync(sheet, range, {}, { unitId: 'book', revision: 1, signal: abort.signal, client,
      access: { assertCurrent: () => { if (stale) throw new Error('stale revision') } } }))
    assert.equal(sheet.cells['0:0'].value.length, 5000)
  }
})

test('a detached or retired workbook ID cannot open or retain a data-tool editor', async t => {
  const h = host(t), unitId = h.state.unitId
  h.state.unitId = undefined
  await vue.nextTick()
  assert.equal(h.controller.canOpen.value, false)
  assert.equal(h.controller.open(), false)
  h.state.unitId = unitId
  await vue.nextTick()
  assert.equal(h.controller.open(), true)
  h.state.unitId = undefined
  await vue.nextTick()
  assert.equal(h.controller.request.value === undefined, true, 'the retired editor must close')
  assert.equal(h.depth(), 0)
  assert.equal(h.focusCount(), 0)
})
