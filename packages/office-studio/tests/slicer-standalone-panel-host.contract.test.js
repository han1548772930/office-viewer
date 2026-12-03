import assert from 'node:assert/strict'
import { test } from 'vitest'
import { toExcelWorkbookView } from '../src/services/excelViewAdapter.ts'
import { prepareSheetViewFormulaModels } from '../src/features/sheet-workbench/sheet-view-formulas.ts'
import { capturePivotTablePanelOwner } from '../src/features/pivot/services/pivot-table-panel-host.ts'
import { preparePivotTablePanelDependencies } from '../src/features/pivot/services/pivot-table-panel-dependencies.ts'
import { captureSlicerPanelOwner, readSlicerPanelControl } from '../src/features/slicer/slicer-panel-owner.ts'
import { insertPanelSlicer } from '../src/features/slicer/slicer-panel-state.ts'
import { applyPanelSlicerSettings, readPanelSlicerSettings } from '../src/features/slicer/slicer-settings-panel-state.ts'
import { applyPanelSlicerCacheOptions, readPanelSlicerCacheOptions } from '../src/features/slicer/slicer-cache-options-panel-state.ts'
import { applyPanelTimelineDateFilter, createTimelineDateFilterDraft, readPanelTimelineDateFilter } from '../src/features/slicer/timeline-range-panel-state.ts'
import { sheetDrawingRefAffectedRanges } from '../src/features/sheet-drawings/sheet-drawing-host.ts'
import { timelineCalendarToSerial } from '../src/features/slicer/timeline-date.ts'
import { connectionFixtureIds as ids, slicerConnectionsWorkbook } from './fixtures/slicer-connections-fixture.js'

// Real model/command/dependency drafts. The small fixture deliberately does not
// replace the production Worker; real Rust transport coverage is a separate browser draft.
// Tests, types, builds, browser, Office samples and benchmarks have not run.
function setup(options = {}) {
  const model = slicerConnectionsWorkbook({ affine: false, ...options })
  let view = toExcelWorkbookView(prepareSheetViewFormulaModels(toExcelWorkbookView(model), undefined, 'en-US').workbook),
    revision = 0, userId = 'local-user', navigationKey = 'same-cell', gate, observer, refuse = false
  const undo = [], redo = [], preparations = []
  const compute = { memoryBudgetBytes: 128 * 1024 * 1024, submit() { throw new Error('Small ownership fixture exceeded the canonical bounded planner') } }
  const standalone = {
    read: () => ({ view, unitId: model.id, sheetId: ids.host, revision, userId, region: 'en-US', navigationKey, active: true }),
    prepare: async (candidate, before, task) => {
      if (gate) await gate.promise
      task.assertCurrent(); preparations.push({ baseRevision: task.baseRevision, aborted: task.signal.aborted })
      return preparePivotTablePanelDependencies(candidate, before, compute, { documentId: model.id, modelRevision: task.baseRevision,
        userId, signal: task.signal, assertCurrent: task.assertCurrent, remainingTimeoutMs: task.remainingTimeoutMs,
        recalculate: async () => { throw new Error('Manual calculation fixture must not silently recalculate formulas') } })
    },
    publish(candidate, owner) {
      if (refuse) return false
      owner.current(); const next = toExcelWorkbookView(candidate), before = structuredClone(view)
      owner.accept(next); view = next; revision += 2; observer?.()
      undo.push({ before, after: structuredClone(view) }); redo.length = 0
      return owner.sameTarget()
    },
    history: () => ({ canUndo: Boolean(undo.length), canRedo: Boolean(redo.length) }),
    navigateHistory: async direction => {
      const entry = (direction === 'undo' ? undo : redo).pop()
      if (!entry) return
      ;(direction === 'undo' ? redo : undo).push(entry)
      view = structuredClone(direction === 'undo' ? entry.before : entry.after); revision++
    },
  }
  const host = { studio: () => undefined, standalone: () => standalone, workbookId: () => model.id, sheetId: () => ids.host, active: () => true }
  const target = { workbookId: model.id, sheetId: ids.host }
  return { host, target, capture: () => capturePivotTablePanelOwner(host),
    state: () => ({ view: structuredClone(view), undo: undo.length, redo: redo.length, revision, preparations: structuredClone(preparations) }),
    observe: callback => { observer = callback }, refuse: () => { refuse = true },
    changeUser: () => { userId = 'another-user' }, navigate: () => { navigationKey = 'another-cell' },
    replace: () => { view = structuredClone(view); revision++ },
    edit: update => { const next = capturePivotTablePanelOwner(host).getWorkbook(); update(next); view = toExcelWorkbookView(next); revision++ },
    hold: () => { let release; const promise = new Promise(resolve => { release = resolve }); gate = { promise, release }; return () => { gate.release(); gate = undefined } },
  }
}
const sourceCells = fixture => fixture.state().view.sheets.find(sheet => sheet.id === ids.source).cells
const rawInput = (owner, slicerId) => ({ ...owner.context(), unitId: owner.unitId, hostSheetId: owner.sheetId, slicerId })
function protect(sheet, ranges) {
  sheet.rangeProtectionRules = [...(sheet.rangeProtectionRules ?? []), { id: 'owner-only', permissionId: 'owner-only', description: '',
    ownerUserId: 'other-owner', allowedUserIds: [], editState: 'onlyMe', viewState: 'othersCanView', ranges }]
}

test('standalone insertion retains the exact executing owner through publication and writes one parent history entry', async () => {
  const fixture = setup(), owner = captureSlicerPanelOwner(fixture.host, fixture.target), before = fixture.state().view, source = sourceCells(fixture)
  let ownPublication = false
  fixture.observe(() => { ownPublication = owner.current(true); if (!ownPublication) owner.cancelPending() })
  const id = await insertPanelSlicer(fixture.host, fixture.target, { pivotTableId: ids.primary, sourceFieldId: '0', type: 'slicer', caption: 'Inserted' },
    owner.context(), { owner, current: () => true })
  const after = fixture.state(); assert.equal(ownPublication, true); assert.equal(after.undo, 1)
  assert.equal(after.view.slicers.find(view => view.id === id).caption, 'Inserted'); assert.equal(after.preparations[0].baseRevision, 0)
  assert.deepEqual(sourceCells(fixture), source); assert.equal(owner.current(), false); assert.equal(owner.current(true), true)
  await fixture.capture().navigateHistory('undo'); assert.deepEqual(fixture.state().view, before)
  await fixture.capture().navigateHistory('redo'); assert.deepEqual(fixture.state().view, after.view)
})

test('mixed settings and geometry commit the snapshot owner once and preserve source cells', async () => {
  const fixture = setup(), snapshot = readPanelSlicerSettings(fixture.host, fixture.target, ids.slicer), source = sourceCells(fixture)
  let acceptedOwnView = false
  fixture.observe(() => { acceptedOwnView = snapshot.owner.current(true) })
  assert.equal(await applyPanelSlicerSettings(snapshot, { caption: 'Changed', rowHeight: 30 },
    { layout: { left: 110, top: 100, width: 220, height: 180 } }), true)
  const state = fixture.state(), view = state.view.slicers.find(view => view.id === ids.slicer)
  assert.equal(acceptedOwnView, true); assert.equal(state.undo, 1); assert.equal(view.caption, 'Changed'); assert.equal(view.rowHeight, 30)
  assert.equal(view.layout.width, 220); assert.deepEqual(sourceCells(fixture), source)
})

test('cache options affect shared views through one command without adding filter selections', async () => {
  const fixture = setup(), before = fixture.state().view, snapshot = readPanelSlicerCacheOptions(fixture.host, fixture.target, ids.slicer)
  assert.equal(await applyPanelSlicerCacheOptions(snapshot, { sortOrder: 'descending', crossFilter: 'showItemsWithNoData', hideItemsWithNoData: false }), true)
  const state = fixture.state(), cache = state.view.slicerCaches.find(cache => cache.id === snapshot.cacheId)
  assert.equal(state.undo, 1); assert.equal(cache.options.sortOrder, 'descending')
  assert.deepEqual(cache.recordSelection, before.slicerCaches.find(cache => cache.id === snapshot.cacheId).recordSelection)
  assert.deepEqual(state.view.slicers.find(view => view.id === ids.slicer).selectedItems, before.slicers.find(view => view.id === ids.slicer).selectedItems)
  await fixture.capture().navigateHistory('undo'); assert.deepEqual(fixture.state().view, before)
})

test('the public exclusive-end timeline range and clearing both round-trip through standalone snapshots and parent history', async () => {
  const fixture = setup(), snapshot = readPanelTimelineDateFilter(fixture.host, fixture.target, ids.timeline), draft = createTimelineDateFilterDraft(snapshot)
  draft.mode = 'range'; draft.range = { startDate: timelineCalendarToSerial('2026-02-01', false), endDate: timelineCalendarToSerial('2026-03-01', false) }
  assert.equal(await applyPanelTimelineDateFilter(snapshot, draft), true); assert.equal(fixture.state().undo, 1)
  const next = readPanelTimelineDateFilter(fixture.host, fixture.target, ids.timeline)
  assert.deepEqual(next.state.range, draft.range)
  const clear = createTimelineDateFilterDraft(next); clear.mode = 'none'
  assert.equal(await applyPanelTimelineDateFilter(next, clear), true); assert.equal(fixture.state().undo, 2)
  assert.deepEqual(readPanelTimelineDateFilter(fixture.host, fixture.target, ids.timeline).state, {})
  await fixture.capture().navigateHistory('undo')
  assert.deepEqual(readPanelTimelineDateFilter(fixture.host, fixture.target, ids.timeline).state.range, draft.range)
})

test('view settings do not require editing an unchanged connected report, but a filter does', async () => {
  const fixture = setup()
  fixture.edit(model => { const pivot = model.pivotTables.find(pivot => pivot.id === ids.primary); protect(model.sheets.find(sheet => sheet.id === ids.host), [pivot.outputRange]) })
  const snapshot = readPanelSlicerSettings(fixture.host, fixture.target, ids.slicer)
  assert.equal(await applyPanelSlicerSettings(snapshot, { caption: 'View only edit' }), true)
  const before = fixture.state(), owner = fixture.capture()
  await assert.rejects(() => owner.execute({ id: 'sheet.command.set-slicer-items', input: { ...rawInput(owner, ids.slicer), selectedItems: ['North'] } }),
    error => error.code === 'permission-denied')
  assert.deepEqual(fixture.state(), before)
})

test('changing shared cache options checks the native footprint of every affected view', async () => {
  const fixture = setup()
  fixture.edit(model => protect(model.sheets.find(sheet => sheet.id === ids.host), sheetDrawingRefAffectedRanges(model, ids.host, [{ kind: 'slicer', id: ids.shared }])))
  const snapshot = readPanelSlicerCacheOptions(fixture.host, fixture.target, ids.slicer), before = fixture.state()
  await assert.rejects(() => applyPanelSlicerCacheOptions(snapshot, { sortOrder: 'descending' }), error => error.code === 'permission-denied')
  assert.deepEqual(fixture.state().view, before.view); assert.equal(fixture.state().undo, before.undo)
})

test('unavailable sources retain display settings and date authoring while live source reads fail', () => {
  const fixture = setup({ filtered: true })
  const priorDate = readPanelTimelineDateFilter(fixture.host, fixture.target, ids.timeline).state
  fixture.edit(model => { model.sheets = model.sheets.filter(sheet => sheet.id !== ids.source) })
  const settings = readPanelSlicerSettings(fixture.host, fixture.target, ids.slicer), date = readPanelTimelineDateFilter(fixture.host, fixture.target, ids.timeline)
  assert.ok(settings.cacheId); assert.deepEqual(date.state, priorDate)
  assert.throws(() => readSlicerPanelControl(settings.owner, ids.slicer, 'slicer'), error => error.code === 'source-missing')
  assert.equal(fixture.state().undo, 0)
})

test.each(['replace', 'changeUser', 'navigate'])('%s during settings preparation cannot publish into a reused standalone target', async action => {
  const fixture = setup(), snapshot = readPanelSlicerSettings(fixture.host, fixture.target, ids.slicer), release = fixture.hold()
  const pending = applyPanelSlicerSettings(snapshot, { caption: 'Late edit' }); fixture[action](); const before = fixture.state().view; release()
  await assert.rejects(() => pending, error => error.code === 'COMPUTE_STALE_RESULT')
  assert.deepEqual(fixture.state().view, before); assert.equal(fixture.state().undo, 0)
})

test.each(['cancelPending', 'revoke'])('%s aborts the real owner signal and preserves parent content/history', async action => {
  const fixture = setup(), snapshot = readPanelSlicerSettings(fixture.host, fixture.target, ids.slicer), before = fixture.state().view, release = fixture.hold()
  const pending = applyPanelSlicerSettings(snapshot, { caption: 'Cancelled edit' }); snapshot.owner[action](); release()
  await assert.rejects(() => pending, error => error.code === 'COMPUTE_CANCELLED' || action === 'revoke' && error.code === 'COMPUTE_STALE_RESULT')
  assert.deepEqual(fixture.state().view, before); assert.equal(fixture.state().undo, 0)
  const next = readPanelSlicerSettings(fixture.host, fixture.target, ids.slicer)
  assert.equal(await applyPanelSlicerSettings(next, { caption: 'Fresh edit' }), true); assert.equal(fixture.state().undo, 1)
})

test('refused publication preserves the settings draft and creates no parent history', async () => {
  const fixture = setup(), snapshot = readPanelSlicerSettings(fixture.host, fixture.target, ids.slicer), before = fixture.state().view, draft = { caption: 'Retained draft' }
  fixture.refuse(); assert.equal(await applyPanelSlicerSettings(snapshot, draft), false)
  assert.deepEqual(draft, { caption: 'Retained draft' }); assert.deepEqual(fixture.state().view, before); assert.equal(fixture.state().undo, 0)
})

test('an empty settings patch does not prepare or publish another parent history record', async () => {
  const fixture = setup(), snapshot = readPanelSlicerSettings(fixture.host, fixture.target, ids.slicer), before = fixture.state()
  assert.equal(await applyPanelSlicerSettings(snapshot, {}), true); assert.equal(snapshot.owner.changed(), false)
  assert.equal(snapshot.owner.current(), true); assert.deepEqual(fixture.state(), before)
})
