// Deferred contracts: execute with the final unified validation queue.
import assert from 'node:assert/strict'
import { onTestFinished, test } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FOffice } from '../src/api/facade.ts'
import { createBlankDocument } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { drawingAffineFromFrame } from '../src/domain/drawing-affine.ts'
import { createParagraph, createTable, runText } from '../src/features/document/model/document-model.ts'
import { normalizeDocumentCharts, setDocumentChartAtom } from '../src/features/document/charts/document-chart-model.ts'
import { documentChartResourceIds, withDocumentChartResourceIds } from '../src/features/document/charts/document-chart-resources.ts'
import { DOCUMENT_CHART_UI_COMMANDS as UI, clearDocumentChartUiEditors } from '../src/api/document-chart-ui-commands.ts'

function chart(id, paragraph) {
  return normalizeDocumentCharts([{ id, type: 'column', revision: 0,
    data: { fields: ['Category', 'Value'], records: [['A', 12], ['B', 18], ['C', 9]] },
    geometry: drawingAffineFromFrame({ left: 0, top: 0, width: 480, height: 320 }),
    placement: { wrappingStyle: 'inline', anchor: { paragraphId: paragraph.id, runId: paragraph.runs[0].id } },
    legend: { visible: true, position: 'bottom' }, categoryField: 0, valueFields: [1],
    xAxis: { scaleType: 'linear' }, yAxis: { scaleType: 'linear' } }])[0]
}
function fixture(options = {}) {
  const model = createBlankDocument(); model.id = 'docs-chart-ui-contract'
  const paragraph = { ...createParagraph(options.text ?? 'Chart insertion source'), id: 'chart-paragraph' }
  model.blocks = [paragraph]
  if (options.chart || options.shared) {
    setDocumentChartAtom(paragraph.runs[0], 'drawing-one')
    model.charts = [withDocumentChartResourceIds(chart('drawing-one', paragraph), { chartId: 'resource-one', dataSourceId: 'data-one' })]
  }
  if (options.shared) {
    const second = { ...createParagraph(), id: 'chart-second-paragraph' }
    setDocumentChartAtom(second.runs[0], 'drawing-two'); model.blocks.push(second)
    model.charts.push(withDocumentChartResourceIds(chart('drawing-two', second), { chartId: options.separate ? 'resource-two' : 'resource-one', dataSourceId: 'data-one' }))
  }
  if (options.table) {
    const table = createTable(2, 2), cell = table.rows[0].cells[0].blocks[0]
    cell.id = 'chart-cell'
    model.blocks.unshift({ ...createParagraph(), id: 'chart-table', type: 'table', runs: [], metadata: { table } })
  }
  if (options.rules) model.permissionRules = options.rules
  const studio = new OfficeStudio({ document: model,
    ...(options.bindIdentity ? { bindServerIdentityOnFirstLogin: true } : { currentUserId: 'member' }) })
  onTestFinished(() => studio.dispose()); studio.activateDocument(model.id)
  const office = FOffice.newAPI(studio), document = office.getActiveDocument()
  const select = (offset = 0) => document.setInputSelection({
    anchor: { blockId: 'chart-paragraph', offset }, focus: { blockId: 'chart-paragraph', offset },
  })
  select(options.chart || options.shared ? 1 : 0)
  return { studio, office, document, select, current: () => document.getModel(),
    history: () => studio.editor.history.units[document.id].undo.length,
    invoke: (id, params = {}) => document.executeChartUiCommand(id, params) }
}
function owner(state) {
  const requests = [], editor = { execute(request) { request.assertCurrent(); requests.push(request); return true } },
    handle = state.document.bindChartUiEditor(editor)
  onTestFinished(() => handle.dispose())
  return { requests, editor, handle }
}

test('canonical and legacy insert UI operations target the document and preserve content/history', () => {
  const state = fixture(), bound = owner(state), before = cloneModel(state.current()), events = []
  const listener = state.studio.events.addEvent('BeforeCommandExecute', event => {
    if (Object.values(UI).includes(event.id)) events.push({ id: event.id, unitId: event.unitId, kind: event.kind })
  })
  onTestFinished(() => listener.dispose())
  for (const id of [UI.insert, UI.legacyEditor]) assert.equal(state.studio.executeCommandSync(id), true)
  assert.deepEqual(events, [UI.insert, UI.legacyEditor].map(id => ({ id, unitId: state.document.id, kind: 'document' })))
  assert.deepEqual(bound.requests.map(request => request.kind), ['insert', 'insert'])
  assert.deepEqual(state.current(), before); assert.equal(state.history(), 0)
})

test('Facade fixes unitId and carries public defaults, explicit body range and version guards', () => {
  const state = fixture(), bound = owner(state), input = state.document.getInputState(), range = {
    startOffset: 3, endOffset: 3, collapsed: true, direction: 'none', segmentId: '', rangeType: 'TEXT',
  }
  assert.equal(state.invoke(UI.insert, { unitId: 'other-unit', defaultChartType: 4, value: 2,
    defaultTableText: 'Label\tValue\nA\t=SUM(2,3)', insertRange: range,
    expectedRevision: state.document.getModelRevision(), expectedHistoryGeneration: state.document.getHistoryGeneration(),
    inputGeneration: input.generation, expectedUserId: 'member' }), true)
  const request = bound.requests[0]
  assert.equal(request.unitId, state.document.id); assert.equal(request.input.defaultChartType, 4)
  assert.equal(request.input.value, 2); assert.deepEqual(request.input.insertRange, range)
  assert.equal(request.selection.focus.offset, 3); assert.equal(request.inputSession.generation, input.generation)
  assert.equal(state.history(), 0)
})

test('canonical edit addresses the public chart resource; legacy also accepts the drawing ID', () => {
  const state = fixture({ chart: true }), bound = owner(state), before = cloneModel(state.current())
  assert.equal(state.invoke(UI.edit, { chartId: 'resource-one', drawingId: 'drawing-one', route: { tab: 'data' } }), true)
  assert.equal(state.invoke(UI.legacyEditor, { chartId: 'drawing-one', route: { tab: 'style', titleKey: 'title' } }), true)
  assert.equal(state.invoke(UI.edit, { chartId: 'drawing-one' }), false)
  assert.equal(bound.requests[0].chart.id, 'drawing-one'); assert.equal(bound.requests[0].input.route.tab, 'data')
  assert.equal(bound.requests[1].input.route.section, 'chartAndAxisTitles')
  assert.deepEqual(state.current(), before); assert.equal(state.history(), 0)
})

test('explicit drawingId disambiguates two drawings of one resource', () => {
  const state = fixture({ shared: true }), bound = owner(state)
  assert.equal(state.invoke(UI.edit, { chartId: 'resource-one', drawingId: 'drawing-two' }), true)
  assert.equal(state.invoke(UI.edit, { chartId: 'resource-one', drawingId: 'missing-drawing' }), false)
  assert.equal(bound.requests.length, 1); assert.equal(bound.requests[0].chart.id, 'drawing-two'); assert.equal(state.history(), 0)
})

test('missing UI owners, missing charts and inactive document units are no-ops', () => {
  const state = fixture({ chart: true }), before = cloneModel(state.current())
  assert.equal(state.invoke(UI.insert), false); assert.equal(state.invoke(UI.edit, { chartId: 'resource-one' }), false)
  const bound = owner(state)
  assert.equal(state.invoke(UI.edit, { chartId: 'missing-resource' }), false)
  state.office.createDocument({ ...createBlankDocument(), id: 'docs-chart-ui-other' })
  assert.equal(state.invoke(UI.insert), false); assert.equal(bound.requests.length, 0)
  assert.deepEqual(state.current(), before); assert.equal(state.history(), 0)
})

test('canonical insertion rejects table and expanded selections; the accepted legacy table extension is preserved', () => {
  const state = fixture({ table: true }), bound = owner(state), point = { blockId: 'chart-table', row: 0, col: 0, cellBlockId: 'chart-cell', offset: 0 }
  state.document.setInputSelection({ anchor: point, focus: point })
  assert.equal(state.invoke(UI.insert), false); assert.equal(state.invoke(UI.legacyEditor), true)
  state.document.setInputSelection({ anchor: { blockId: 'chart-paragraph', offset: 0 }, focus: { blockId: 'chart-paragraph', offset: 2 } })
  assert.equal(state.invoke(UI.insert), false)
  assert.equal(bound.requests.length, 1); assert.equal(state.history(), 0)
})

test('invalid parameter objects and incompatible operation parameters are rejected before any owner or accessor read', () => {
  const state = fixture({ chart: true }), bound = owner(state)
  for (const input of [null, [], 'chart', { value: '4' }, { value: 99999 }, { defaultChartType: Number.NaN },
    { defaultTableText: [] }, { expectedRevision: -1 }, { inputGeneration: 0.5 }, { expectedUserId: '' },
    { unknown: true }, { insertRange: { startOffset: 0, endOffset: 0, collapsed: true, hidden: true } },
    { insertRange: { startOffset: -1, endOffset: 0, collapsed: true } }]) assert.throws(() => state.invoke(UI.insert, input))
  for (const input of [{}, { chartId: 'resource-one', value: 4 }, { chartId: 'resource-one', defaultTableText: 'A\n1' },
    { chartId: 'resource-one', insertRange: { startOffset: 0, endOffset: 0, collapsed: true } },
    { chartId: 'resource-one', route: { tab: 'data', section: 'series' } },
    { chartId: 'resource-one', route: { tab: 'style', section: 'gauge' } }]) assert.throws(() => state.invoke(UI.edit, input))
  assert.throws(() => state.invoke(UI.insert, { chartId: 'resource-one' }))
  let reads = 0
  const accessor = {}
  Object.defineProperty(accessor, 'defaultTableText', { enumerable: true, get() { reads++; return 'A\n1' } })
  assert.throws(() => state.invoke(UI.insert, accessor))
  assert.equal(reads, 0); assert.equal(bound.requests.length, 0); assert.equal(state.history(), 0)
})

for (const id of Object.values(UI)) test(`canceling or locking ${id} prevents opening the editor`, () => {
  const state = fixture({ chart: true }), bound = owner(state), params = id === UI.edit ? { chartId: 'resource-one' } : {}, before = cloneModel(state.current())
  const listener = state.studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === id) event.cancel = true })
  onTestFinished(() => listener.dispose())
  assert.equal(state.invoke(id, params), false); listener.dispose()
  const lock = state.studio.acquireCommandLock([id], { id: 'chart-ui-lock', message: 'Chart UI locked' }, { unitId: state.document.id })
  onTestFinished(() => lock.dispose())
  assert.throws(() => state.invoke(id, params))
  assert.equal(bound.requests.length, 0); assert.deepEqual(state.current(), before); assert.equal(state.history(), 0)
})

for (const [id, alias, params] of [[UI.insert, UI.legacyEditor, {}], [UI.edit, UI.legacyEditor, { chartId: 'resource-one' }],
  [UI.legacyEditor, UI.insert, {}], [UI.legacyEditor, UI.edit, { chartId: 'drawing-one' }]]) {
  test(`${id} honors its ${alias} operation lock`, () => {
    const state = fixture({ chart: true }), bound = owner(state), lock = state.studio.acquireCommandLock([alias],
      { id: 'chart-ui-alias-lock', message: 'Chart UI alias locked' }, { unitId: state.document.id })
    onTestFinished(() => lock.dispose())
    assert.equal(state.invoke(id, params), false); assert.equal(bound.requests.length, 0); assert.equal(state.history(), 0)
  })
}

for (const change of ['selection', 'parameters', 'accessor', 'owner', 'history', 'reopen', 'unit', 'model', 'facade']) {
  test(`a BeforeCommandExecute ${change} change cannot redirect an accepted chart request`, () => {
    const state = fixture(), bound = owner(state), before = cloneModel(state.current()); let reads = 0
    const listener = state.studio.events.addEvent('BeforeCommandExecute', event => {
      if (event.id !== UI.insert) return
      if (change === 'selection') state.select(2)
      if (change === 'parameters') event.params.defaultTableText = 'Label\tValue\nB\t99'
      if (change === 'accessor') Object.defineProperty(event.params, 'defaultTableText', { enumerable: true, get() { reads++; return 'A\n99' } })
      if (change === 'owner') state.document.bindChartUiEditor({ execute() { throw new Error('Replacement owner must not run') } })
      if (change === 'history') state.studio.editor.history.clear(state.document.id)
      if (change === 'reopen') { state.office.disposeUnit(state.document.id); state.office.createDocument(cloneModel(before)) }
      if (change === 'unit') state.office.createDocument({ ...createBlankDocument(), id: 'docs-chart-observer-unit' })
      if (change === 'model') state.document.appendParagraph('Observer content')
      if (change === 'facade') state.document.dispose()
    })
    onTestFinished(() => listener.dispose())
    assert.throws(() => state.invoke(UI.insert, { defaultTableText: 'Label\tValue\nA\t12' }))
    assert.equal(reads, 0); assert.equal(bound.requests.length, 0)
    if (change !== 'model') assert.equal(state.history(), 0)
  })
}

test('verified identity changes reject the original owner before opening', () => {
  const state = fixture({ bindIdentity: true }), bound = owner(state), userId = state.studio.currentUserId
  const listener = state.studio.events.addEvent('BeforeCommandExecute', event => {
    if (event.id === UI.insert) state.studio.bindAuthenticatedServerIdentity('verified-member')
  })
  onTestFinished(() => listener.dispose())
  assert.throws(() => state.invoke(UI.insert, { expectedUserId: userId }))
  assert.equal(bound.requests.length, 0); assert.equal(state.history(), 0)
})

for (const action of ['view', 'edit']) test(`denied ${action} permission prevents insert and edit UI exposure`, () => {
  const state = fixture({ chart: true, rules: [{ id: `chart-${action}-denied`, scope: 'document', action, effect: 'deny', userIds: ['member'] }] }), bound = owner(state)
  assert.throws(() => state.invoke(UI.insert)); assert.throws(() => state.invoke(UI.edit, { chartId: 'resource-one' }))
  assert.equal(bound.requests.length, 0); assert.equal(state.history(), 0)
})

test('revoked service read grants prevent the chart editor despite unchanged local permissions', () => {
  const state = fixture({ chart: true }), bound = owner(state), guard = state.studio.registerContentReadGuard(state.document.id, () => { throw new Error('Chart service read revoked') })
  onTestFinished(() => guard.dispose())
  assert.throws(() => state.invoke(UI.insert), /Chart service read revoked/)
  assert.throws(() => state.invoke(UI.edit, { chartId: 'resource-one' }), /Chart service read revoked/)
  assert.equal(bound.requests.length, 0); assert.equal(state.history(), 0)
})

test('disposing a previous registration cannot release a replacement using the same callbacks', () => {
  const state = fixture(), bound = owner(state), replacement = state.document.bindChartUiEditor(bound.editor)
  onTestFinished(() => replacement.dispose()); bound.handle.dispose()
  assert.equal(state.invoke(UI.insert), true); assert.equal(bound.requests.length, 1)
  clearDocumentChartUiEditors(state.studio, state.document.id)
  assert.throws(() => bound.requests[0].assertCurrent()); assert.equal(state.invoke(UI.insert), false)
  assert.equal(state.history(), 0)
})

test('class UI owners retain their receiver and the originally bound callback', () => {
  const state = fixture()
  class Editor { calls = 0; execute(request) { request.assertCurrent(); this.calls++; return true } }
  const editor = new Editor(), handle = state.document.bindChartUiEditor(editor)
  onTestFinished(() => handle.dispose())
  editor.execute = () => { throw new Error('A later property edit must not replace the bound callback') }
  assert.equal(state.invoke(UI.insert), true); assert.equal(editor.calls, 1); assert.equal(state.history(), 0)
})

test('a disposed Facade cannot open a new UI owner or release the document model', () => {
  const state = fixture(), bound = owner(state), before = cloneModel(state.current())
  state.document.dispose()
  assert.equal(state.document.isDisposed, true)
  assert.throws(() => state.invoke(UI.insert)); assert.throws(() => state.document.bindChartUiEditor(bound.editor))
  assert.deepEqual(state.studio.getDocumentModel(state.document.id), before)
})

for (const change of ['value', 'accessor']) test(`a Before callback editing the original Facade parameters by ${change} cannot be hidden by a clone`, () => {
  const state = fixture(), bound = owner(state), params = { defaultTableText: 'Category\tValue\nA\t12' }; let reads = 0
  const listener = state.studio.events.addEvent('BeforeCommandExecute', event => {
    if (event.id !== UI.insert) return
    if (change === 'value') params.defaultTableText = 'Category\tValue\nA\t99'
    else Object.defineProperty(params, 'defaultTableText', { enumerable: true, get() { reads++; return 'Category\tValue\nA\t99' } })
  })
  onTestFinished(() => listener.dispose())
  assert.throws(() => state.invoke(UI.insert, params)); assert.equal(reads, 0); assert.equal(bound.requests.length, 0); assert.equal(state.history(), 0)
})

test('ordinary content edits retain the mounted UI owner and Facade disposal permits a fresh binding', () => {
  const state = fixture(), bound = owner(state)
  state.document.appendParagraph('Ordinary content edit'); state.select(2)
  assert.equal(state.invoke(UI.insert), true); assert.equal(bound.requests.length, 1)
  state.document.dispose()
  const fresh = state.office.getActiveDocument(), requests = [], binding = fresh.bindChartUiEditor({ execute(request) { request.assertCurrent(); requests.push(request); return true } })
  onTestFinished(() => binding.dispose())
  assert.equal(fresh.executeChartUiCommand(UI.insert), true); assert.equal(requests.length, 1); assert.equal(bound.requests.length, 1)
})

for (const text of ['', 'Trailing source']) test(`inserting a chart below the final ${text ? 'text' : 'empty'} paragraph commits one transaction`, () => {
  const state = fixture({ text }), before = cloneModel(state.current()), paragraph = state.current().blocks[0], input = chart('drawing-below', paragraph)
  const result = state.document.executeCommand({ id: 'doc.command.insert-chart', standalone: true, afterBlockId: paragraph.id, chart: {
    ...input, placement: { wrappingStyle: 'inline', anchor: { paragraphId: paragraph.id, position: 'paragraph-start' } },
  } }, state.document.getInputState().location.selection)
  assert.equal(result.changed, true); assert.equal(state.history(), 1)
  assert.deepEqual(state.current().blocks.map(block => runText(block.runs)), [text, '\uFFFC'])
  assert.equal(state.current().charts[0].placement.anchor.paragraphId, state.current().blocks[1].id)
  assert.equal(state.document.undo(), true); assert.deepEqual(state.current(), before)
  assert.equal(state.document.redo(), true); assert.deepEqual(state.current().blocks.map(block => runText(block.runs)), [text, '\uFFFC'])
})

for (const offset of [0, 5, 22]) test(`standalone chart insertion at ${offset} preserves text with one undoable transaction`, () => {
  const state = fixture(), before = cloneModel(state.current()), paragraph = state.current().blocks[0], sourceText = runText(paragraph.runs), point = { blockId: paragraph.id, offset },
    input = chart('drawing-inserted', paragraph)
  const result = state.document.executeCommand({ id: 'doc.command.insert-chart', standalone: true, chart: {
    ...input, placement: { wrappingStyle: 'inline', anchor: { paragraphId: paragraph.id, position: 'offset', offset } },
  } }, { anchor: point, focus: point })
  assert.equal(result.changed, true); assert.equal(state.history(), 1)
  const blocks = state.current().blocks, inserted = state.current().charts[0], texts = blocks.map(block => runText(block.runs))
  assert.equal(texts.filter(text => text === '\uFFFC').length, 1)
  assert.equal(texts.filter(text => text !== '\uFFFC').join(''), sourceText)
  assert.equal(runText(blocks.find(block => block.id === inserted.placement.anchor.paragraphId).runs), '\uFFFC')
  assert.equal(documentChartResourceIds(inserted).chartId, 'chart-drawing-inserted')
  assert.equal(state.document.undo(), true); assert.deepEqual(state.current(), before)
  assert.equal(state.document.redo(), true); assert.deepEqual(state.current().blocks.map(block => runText(block.runs)), texts)
})

test('standalone insertion reuses an empty paragraph without creating extra empty blocks', () => {
  const state = fixture({ text: '' }), paragraph = state.current().blocks[0], input = chart('drawing-empty', paragraph)
  assert.equal(state.document.executeCommand({ id: 'doc.command.insert-chart', standalone: true, chart: {
    ...input, placement: { wrappingStyle: 'inline', anchor: { paragraphId: paragraph.id, position: 'offset', offset: 0 } },
  } }, state.document.getInputState().location.selection).changed, true)
  assert.equal(state.current().blocks.length, 1); assert.equal(runText(state.current().blocks[0].runs), '\uFFFC')
  assert.equal(state.history(), 1)
})

import { effectScope, nextTick } from 'vue'
import { useDocumentChartEditor } from '../src/components/document/use-document-chart-editor.ts'
import { executeDocumentChartCommand } from '../src/features/document/commands/document-chart-commands.ts'

function sharedEditor(separate = true) {
  const state = fixture({ shared: true, separate }), model = cloneModel(state.current()), scope = effectScope()
  onTestFinished(() => scope.stop())
  const point = { blockId: 'chart-paragraph', offset: 1 }, selection = { anchor: point, focus: point }
  const permission = { documentId: model.id, userId: 'member' }
  const commands = []
  const editor = scope.run(() => useDocumentChartEditor({
    source: () => model, model: () => model, selection: () => selection, permission: () => permission, inactive: () => false,
    host: () => undefined, session: () => undefined, focus() {},
    execute(command) {
      commands.push(command)
      executeDocumentChartCommand(model, selection, command, permission, () => assert.fail('data edits must preserve the drawing anchor'))
      return true
    },
  }))
  assert.equal(editor.show('drawing-one'), true)
  const next = cloneModel(editor.draft.value)
  next.data.records[0][1] = 45
  return { editor, model, next, commands }
}

for (const mode of ['updateShared', 'duplicateIfShared']) test(`chart panel submits ${mode} as a single resource edit`, () => {
  const { editor, model, next, commands } = sharedEditor()
  assert.equal(editor.sharedData.value.editable, true)
  editor.apply(next, mode)
  assert.equal(editor.error.value, '')
  assert.equal(commands.length, 1)
  assert.equal(commands[0].dataEditMode, mode)
  assert.deepEqual(model.charts.map(chart => chart.data.records[0][1]), [45, mode === 'updateShared' ? 45 : 12])
  assert.equal(model.charts[0].metadata.publicChartIds.dataSourceId === 'data-one', mode === 'updateShared')
})

test('shared chart edits recheck access at commit and distinguish repeated drawings from separate owners', () => {
  const repeated = sharedEditor(false)
  assert.equal(repeated.editor.sharedData.value, undefined)
  const { editor, model, next, commands } = sharedEditor()
  assert.equal(editor.sharedData.value.editable, true)
  model.permissionRules = [{ id: 'restricted-peer', scope: 'paragraph', targetId: 'chart-second-paragraph', action: 'edit', effect: 'deny', userIds: ['member'] }]
  editor.apply(next, 'updateShared')
  assert.equal(commands.length, 0)
  assert.equal(editor.open.value, true)
  assert.ok(editor.error.value)
  assert.deepEqual(model.charts.map(chart => chart.data.records[0][1]), [12, 12])
  editor.apply(next, 'duplicateIfShared')
  assert.deepEqual(model.charts.map(chart => chart.data.records[0][1]), [45, 12])
})

test('closed chart dialogs reject delayed deletes, release their draft and cannot steal a reopened session', async () => {
  const state = fixture({ chart: true }), scope = effectScope()
  onTestFinished(() => scope.stop())
  let focused = 0, deletes = 0
  const point = { blockId: 'chart-paragraph', offset: 1 }, model = state.current()
  const editor = scope.run(() => useDocumentChartEditor({
    source: () => model, model: () => model, selection: () => ({ anchor: point, focus: point }),
    permission: () => ({ documentId: model.id, userId: 'member' }), inactive: () => false,
    host: () => undefined, session: () => undefined, focus: () => focused++, execute: () => { deletes++; return false },
  }))
  assert.equal(editor.show('drawing-one'), true)
  editor.remove(); assert.equal(deletes, 1); assert.equal(editor.open.value, true); assert.ok(editor.error.value)
  editor.close(); editor.remove(); assert.equal(deletes, 1)
  editor.closed(); assert.equal(editor.show('drawing-one'), true)
  await nextTick(); assert.equal(focused, 0); assert.ok(editor.draft.value)
  editor.close(); editor.closed(); await nextTick()
  assert.equal(focused, 1); assert.equal(editor.draft.value, undefined); assert.equal(editor.current(), false)
})
