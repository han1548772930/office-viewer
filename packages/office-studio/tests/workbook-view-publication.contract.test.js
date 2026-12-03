import assert from 'node:assert/strict'
import { afterAll, beforeAll, test } from 'vitest'
import { resolve } from 'node:path'
import { createServer } from 'vite'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { toExcelWorkbookView, toExcelWorkbookViewAsync } from '../src/services/excelViewAdapter.ts'
import { cloneWorkbookModelAsync } from '../src/services/workbook-snapshot-preparation.ts'
import { prepareWorkbookViewPublication, takePreparedWorkbookView } from '../src/services/workbook-view-publication.ts'

let server, api, publication
beforeAll(async () => {
  server = await createServer({ configFile: resolve(process.cwd(), 'vite.config.ts'), root: process.cwd(),
    server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' })
  api = await server.ssrLoadModule('/packages/office-studio/src/index.ts')
  publication = await server.ssrLoadModule('/packages/office-studio/src/services/workbook-view-publication.ts')
})
afterAll(async () => { await server?.close() })
function source(count = 1025) {
  const workbook = createBlankWorkbook(), sheet = workbook.sheets[0]
  workbook.id = 'publication-workbook'
  workbook.calculationMode = 'manual'; workbook.defaultStyle = { font: { family: 'Aptos', size: 12 } }
  workbook.metadata = { opaque: { values: [null, '😀', 3] } }
  sheet.columnCount = 4; sheet.rowCount = count
  for (let row = 0; row < count; row++) {
    const cell = createCell(row, 0, row % 2 ? `Text ${row}` : row)
    cell.authoredStyle = { fill: '#abcdef', font: { script: 'superscript' } }
    cell.metadata = { opaque: row, omitted: undefined }; sheet.cells[cell.id] = cell
  }
  return workbook
}
const scope = model => ({ unitId: model.id, modelRevision: 4, region: 'zh-CN' })

test('cooperative snapshots match the ordinary JSON codec and retain independent nested author owners', async () => {
  const workbook = source(), before = cloneModel(workbook)
  let yields = 0
  const result = await cloneWorkbookModelAsync(workbook, { yieldHost: async () => { yields++ } })
  assert.ok(yields >= 2); assert.deepEqual(result, before)
  result.sheets[0].cells['0:0'].authoredStyle.font.script = 'baseline'
  result.metadata.opaque.values.push('Changed')
  assert.deepEqual(cloneModel(workbook), before)
})

test('async views use the same projection including extents and source metadata without sharing mutable cells', async () => {
  const workbook = source(), before = cloneModel(workbook)
  let yields = 0
  const result = await toExcelWorkbookViewAsync(workbook, { yieldHost: async () => { yields++ } })
  assert.ok(yields >= 2); assert.deepEqual(result, toExcelWorkbookView(workbook))
  result.sheets[0].cells.A1.authoredStyle.fill = '#123456'
  assert.deepEqual(cloneModel(workbook), before)
})

for (const prepare of [cloneWorkbookModelAsync, toExcelWorkbookViewAsync]) test(`${prepare.name} rejects cancellation at a host yield with no partial publication`, async () => {
  const workbook = source(), before = cloneModel(workbook)
  let cancelled = false
  await assert.rejects(prepare(workbook, { check: () => { if (cancelled) throw new Error('Cancelled') },
    yieldHost: async () => { cancelled = true } }), /Cancelled/)
  assert.deepEqual(cloneModel(workbook), before)
})

test('a completed view requires model identity, revision and region and belongs to one UI owner', async () => {
  const workbook = source(2), context = scope(workbook), owner = {}, other = {}
  await prepareWorkbookViewPublication(workbook, context)
  assert.equal(takePreparedWorkbookView(cloneModel(workbook), owner, context), undefined)
  assert.equal(takePreparedWorkbookView(workbook, owner, { ...context, modelRevision: 5 }), undefined)
  assert.equal(takePreparedWorkbookView(workbook, owner, { ...context, region: 'en-US' }), undefined)
  const view = takePreparedWorkbookView(workbook, owner, context)
  assert.deepEqual(view, toExcelWorkbookView(workbook))
  assert.equal(takePreparedWorkbookView(workbook, owner, context), view)
  assert.equal(takePreparedWorkbookView(workbook, other, context), undefined)
})

test('cancelling view preparation never leaves a completed cache entry', async () => {
  const workbook = source(), context = scope(workbook)
  let cancelled = false
  await assert.rejects(prepareWorkbookViewPublication(workbook, context, { check: () => { if (cancelled) throw new Error('Cancelled') },
    yieldHost: async () => { cancelled = true } }), /Cancelled/)
  assert.equal(takePreparedWorkbookView(workbook, {}, context), undefined)
})

test('a real asynchronous edit publishes a completed view with one independent history entry and survives undo/redo', async () => {
  const workbook = source(2), studio = new api.OfficeStudio({ workbook, region: 'zh-CN', initialFormulaComputing: api.CalculationMode.NO_CALCULATION })
  try {
    const unitId = workbook.id, before = cloneModel(studio.getWorkbookModel(unitId)), owner = {}
    const events = []
    studio.events.addEvent('ContentChanged', () => {
      const model = studio.getWorkbookModel(unitId)
      const view = publication.takePreparedWorkbookView(model, owner, { unitId, modelRevision: studio.getWorkbookRevision(unitId), region: 'zh-CN' })
      if (view) events.push({ model, view })
    })
    const pending = studio.commitWorkbookAsync(unitId, 'Large format', draft => {
      for (let row = 2; row < 1025; row++) draft.sheets[0].cells[`${row}:0`] = createCell(row, 0, null)
      draft.sheets[0].rowCount = 1025
    }, { recalculate: false })
    assert.deepEqual(cloneModel(studio.getWorkbookModel(unitId)), before)
    assert.equal(await pending, true)
    const applied = cloneModel(studio.getWorkbookModel(unitId))
    assert.equal(events.length, 1); assert.equal(Object.keys(events[0].view.sheets[0].cells).length, 1025)
    assert.equal(studio.editor.history.units[unitId].undo.length, 1)
    events[0].view.sheets[0].cells.A1.background = '#000000'
    assert.deepEqual(cloneModel(studio.getWorkbookModel(unitId)), applied)
    studio.editor.history.undo(unitId); assert.deepEqual(cloneModel(studio.getWorkbookModel(unitId)), before)
    studio.editor.history.redo(unitId); assert.deepEqual(cloneModel(studio.getWorkbookModel(unitId)), applied)
  } finally { studio.dispose() }
})

test('view preparation failures and cancellation during normalization leave author, revision and history unchanged', async () => {
  for (const cancellation of [false, true]) {
    const workbook = source(2), studio = new api.OfficeStudio({ workbook, region: 'zh-CN', initialFormulaComputing: api.CalculationMode.NO_CALCULATION })
    try {
      const unitId = workbook.id, before = cloneModel(studio.getWorkbookModel(unitId)), revision = studio.getWorkbookRevision(unitId)
      const controller = new AbortController()
      let candidate
      const pending = studio.commitWorkbookAsync(unitId, 'Rejected format', draft => {
        candidate = draft
        for (let row = 2; row < 1025; row++) draft.sheets[0].cells[`${row}:0`] = createCell(row, 0, null)
      }, { recalculate: false, prepareAsyncView: true, signal: controller.signal,
        assertCurrent: () => { if (cancellation && candidate?.sheets[0].cells['500:0']?.styleMaterialized) controller.abort() },
        prepareView: cancellation ? undefined : () => { throw new Error('View rejected') } })
      await assert.rejects(pending, error => cancellation ? error.code === 'COMPUTE_CANCELLED' : error.message === 'View rejected')
      assert.deepEqual(cloneModel(studio.getWorkbookModel(unitId)), before)
      assert.equal(studio.getWorkbookRevision(unitId), revision); assert.equal(studio.editor.history.units[unitId].undo.length, 0)
      assert.equal(publication.takePreparedWorkbookView(studio.getWorkbookModel(unitId), {}, { unitId, modelRevision: revision, region: 'zh-CN' }), undefined)
    } finally { studio.dispose() }
  }
})

test('explicit asynchronous view opt-out and ordinary synchronous commits retain their publication behavior', async () => {
  for (const synchronous of [false, true]) {
    const workbook = source(2), studio = new api.OfficeStudio({ workbook, region: 'zh-CN', initialFormulaComputing: api.CalculationMode.NO_CALCULATION })
    try {
      const unitId = workbook.id, owner = {}
      const update = draft => { draft.sheets[0].cells['0:0'].value = 'Changed' }
      const result = synchronous
        ? studio.commitWorkbook(unitId, 'Synchronous edit', update, { recalculate: false })
        : await studio.commitWorkbookAsync(unitId, 'Opt-out edit', update, { recalculate: false, prepareAsyncView: false })
      assert.equal(result, true)
      const model = studio.getWorkbookModel(unitId)
      assert.equal(model.sheets[0].cells['0:0'].value, 'Changed')
      assert.equal(publication.takePreparedWorkbookView(model, owner,
        { unitId, modelRevision: studio.getWorkbookRevision(unitId), region: 'zh-CN' }), undefined)
      assert.equal(studio.editor.history.units[unitId].undo.length, 1)
    } finally { studio.dispose() }
  }
})

test('publication-only author checks reject a stale command owner before content, revision or history is published', async () => {
  const workbook = source(2), studio = new api.OfficeStudio({ workbook, region: 'zh-CN', initialFormulaComputing: api.CalculationMode.NO_CALCULATION })
  try {
    const unitId = workbook.id, before = cloneModel(studio.getWorkbookModel(unitId)), revision = studio.getWorkbookRevision(unitId)
    let publicationChecks = 0, cooperativeChecks = 0
    await assert.rejects(studio.commitWorkbookAsync(unitId, 'Rejected command', draft => {
      draft.sheets[0].cells['0:0'].value = 'Candidate'
    }, { recalculate: false, assertCurrent: () => { cooperativeChecks++ },
      assertPublicationCurrent: () => { publicationChecks++; throw new Error('Author source became stale') } }),
    /Author source became stale/)
    assert.ok(cooperativeChecks > 1); assert.equal(publicationChecks, 1)
    assert.deepEqual(cloneModel(studio.getWorkbookModel(unitId)), before)
    assert.equal(studio.getWorkbookRevision(unitId), revision)
    assert.equal(studio.editor.history.units[unitId].undo.length, 0)
  } finally { studio.dispose() }
})

test('a publication hook cannot authorize in-place author changes or run again while undoing and redoing history', async () => {
  for (const mutateLive of [false, true]) {
    const workbook = source(2), studio = new api.OfficeStudio({ workbook, region: 'zh-CN', initialFormulaComputing: api.CalculationMode.NO_CALCULATION })
    try {
      const unitId = workbook.id, before = cloneModel(studio.getWorkbookModel(unitId)), revision = studio.getWorkbookRevision(unitId)
      let publicationChecks = 0
      const pending = studio.commitWorkbookAsync(unitId, 'Guarded command', draft => {
        draft.sheets[0].cells['0:0'].value = 'Candidate'
      }, { recalculate: false, assertPublicationCurrent: () => {
        publicationChecks++
        if (mutateLive) studio.getWorkbookModel(unitId).sheets[0].cells['1:0'].value = 'New author edit'
      } })
      if (mutateLive) {
        await assert.rejects(pending, error => error.code === 'COMPUTE_STALE_RESULT')
        const expected = cloneModel(before); expected.sheets[0].cells['1:0'].value = 'New author edit'
        assert.deepEqual(cloneModel(studio.getWorkbookModel(unitId)), expected)
        assert.equal(studio.getWorkbookRevision(unitId), revision)
        assert.equal(studio.editor.history.units[unitId].undo.length, 0)
      } else {
        assert.equal(await pending, true)
        assert.ok(publicationChecks > 0)
        const applied = cloneModel(studio.getWorkbookModel(unitId)), count = publicationChecks
        studio.editor.history.undo(unitId); assert.deepEqual(cloneModel(studio.getWorkbookModel(unitId)), before)
        studio.editor.history.redo(unitId); assert.deepEqual(cloneModel(studio.getWorkbookModel(unitId)), applied)
        assert.equal(publicationChecks, count)
      }
    } finally { studio.dispose() }
  }
})
