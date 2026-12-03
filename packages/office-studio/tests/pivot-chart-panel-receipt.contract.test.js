import assert from 'node:assert/strict'
import { resolve } from 'node:path'
import { afterAll, beforeAll, onTestFinished, test, vi } from 'vitest'
import { createServer } from 'vite'
import { pivotChartUIIds as ids, pivotChartUIWorkbook } from './fixtures/pivot-chart-ui-fixture.js'

let server, api, component, vue
beforeAll(async () => {
  server = await createServer({ configFile: resolve(process.cwd(), 'vite.config.ts'), root: process.cwd(),
    server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' })
  ;[api, component, vue] = await Promise.all([
    server.ssrLoadModule('/packages/office-studio/src/index.ts'),
    server.ssrLoadModule('/packages/office-studio/src/components/spreadsheet/PivotChartPanel.vue').then(module => module.default),
    import('vue'),
  ])
})
afterAll(async () => { await server?.close() })

// Mount the actual panel setup and its watchers in Vue's runtime. The renderer
// keeps only host nodes; DOM/Ant controls and native Worker coverage stay in the
// browser suites. No replacement command, owner or readiness predicate is used.
function renderer() {
  const node = (type, text = '') => ({ type, text, children: [], props: {}, parent: null })
  const remove = value => {
    if (!value.parent) return
    const index = value.parent.children.indexOf(value)
    if (index >= 0) value.parent.children.splice(index, 1)
    value.parent = null
  }
  return vue.createRenderer({
    createElement: type => node(type), createText: text => node('text', text), createComment: text => node('comment', text),
    patchProp: (value, key, _before, after) => { value.props[key] = after },
    insert(value, parent, anchor) {
      remove(value)
      const index = anchor ? parent.children.indexOf(anchor) : -1
      parent.children.splice(index < 0 ? parent.children.length : index, 0, value); value.parent = parent
    },
    remove, setText: (value, text) => { value.text = text }, setElementText: (value, text) => { value.text = text },
    parentNode: value => value.parent,
    nextSibling: value => value.parent?.children[value.parent.children.indexOf(value) + 1] ?? null,
  })
}

function setup({ existing = false } = {}) {
  const studio = new api.OfficeStudio({ workbook: pivotChartUIWorkbook(), bindServerIdentityOnFirstLogin: true })
  const book = api.FOffice.newAPI(studio).getActiveWorkbook(), events = []
  const props = vue.shallowReactive({ open: true, active: true, studio, workbookId: ids.unit, sheetId: ids.host,
    chartId: existing ? ids.linked : undefined, sourceKind: 'pivotTable', pivotTableId: ids.primary })
  let subject, stopped = false
  const wrapper = { props: component.props, emits: component.emits,
    setup(current, context) { subject = component.setup(current, context); return () => null } }
  const app = renderer().createApp({ setup: () => () => vue.h(wrapper, { ...props,
    'onUpdate:open': value => { props.open = value }, onApplied: chartId => events.push(chartId) }) })
  // Vite's SSR transform records SFC modules even when setup is mounted in
  // an in-memory renderer rather than through renderToString().
  app.provide(vue.ssrContextKey, { modules: new Set() })
  app.mount({ children: [] })
  const stop = () => { if (!stopped) { stopped = true; app.unmount() } }
  onTestFinished(() => { stop(); studio.dispose() })
  const snapshot = () => ({ workbook: JSON.parse(JSON.stringify(book.save())), revision: studio.getWorkbookRevision(ids.unit),
    undo: studio.editor.history.units[ids.unit].undo.length, redo: studio.editor.history.units[ids.unit].redo.length })
  const ready = async () => {
    await vi.waitFor(() => { assert.equal(subject.sourceLoading.value, false); subject.assertReady() }, { timeout: 5000 })
  }
  return { studio, book, props, subject, events, snapshot, ready, stop }
}

for (const existing of [false, true]) test(`${existing ? 'configure' : 'insert'} acknowledges its own publication through the actual panel and retains one history entry`, async () => {
  const f = setup({ existing }); await f.ready()
  const before = f.snapshot(), oldOwner = f.subject.owner.value
  f.subject.draft.value.title = existing ? 'Configured through panel' : 'Inserted through panel'
  await f.subject.mutate('apply')
  assert.equal(f.subject.status.value, existing ? '透视图设置已更新。' : '已创建透视图。')
  assert.equal(f.subject.stale.value, false); assert.equal(f.subject.busy.value, false)
  assert.equal(f.subject.error.value, ''); assert.equal(f.events.length, 1)
  const after = f.snapshot(), chartId = f.subject.draft.value.chartId
  assert.equal(after.revision, before.revision + 1); assert.equal(after.undo, before.undo + 1)
  assert.equal(after.workbook.charts.find(chart => chart.id === chartId).pivotTableId, ids.primary)
  assert.equal(oldOwner.current(), false); assert.equal(f.subject.owner.value.current(), true)
  f.stop(); f.book.undo(); assert.deepEqual(f.snapshot().workbook, before.workbook)
  f.book.redo(); assert.deepEqual(f.snapshot().workbook, after.workbook)
  const reopened = new api.OfficeStudio({ workbook: after.workbook })
  try { assert.deepEqual(reopened.getWorkbookModel(ids.unit).charts.find(chart => chart.id === chartId),
    after.workbook.charts.find(chart => chart.id === chartId)) } finally { reopened.dispose() }
})

test('saving the exact own publication in a command observer keeps the panel receipt and saved state', async () => {
  const f = setup({ existing: true }); await f.ready()
  f.subject.draft.value.title = 'Saved panel publication'
  f.studio.events.addEvent('CommandExecuted', event => {
    if (event.id === 'sheet.command.configure-pivot-chart' && event.unitId === ids.unit) f.studio.editor.history.markSaved(ids.unit)
  })
  await f.subject.mutate('apply')
  assert.equal(f.subject.status.value, '透视图设置已更新。'); assert.equal(f.subject.stale.value, false)
  assert.equal(f.studio.editor.history.isDirty(ids.unit), false); assert.equal(f.events.length, 1)
})

test('reapplying the actual freshly loaded panel draft acknowledges a no-op without another history or dirty change', async () => {
  const f = setup({ existing: true }); await f.ready()
  f.subject.draft.value.title = 'First apply'; await f.subject.mutate('apply'); await f.ready()
  f.studio.editor.history.markSaved(ids.unit)
  const before = f.snapshot()
  await f.subject.mutate('apply')
  assert.equal(f.subject.status.value, '设置没有变化。'); assert.equal(f.subject.stale.value, false)
  assert.deepEqual(f.snapshot(), before); assert.equal(f.events.length, 1)
})

for (const [name, steer] of [
  ['foreign content', f => f.book.getSheetBySheetId(ids.source).getRange('E4').setValue(123)],
  ['worksheet navigation', f => f.book.setActiveSheet(ids.other)],
  ['user identity', f => assert.equal(f.studio.bindAuthenticatedServerIdentity('peer'), true)],
  ['history generation', f => f.studio.editor.history.clear(ids.unit)],
]) test(`${name} during a held real dispatch refuses the older panel draft and preserves the newer author`, async () => {
  const f = setup({ existing: true }); await f.ready()
  const execute = f.studio.executeCommand
  let entered, release
  const started = new Promise(resolveStarted => { entered = resolveStarted })
  const gate = new Promise(resolveGate => { release = resolveGate })
  f.studio.executeCommand = async function(...args) { entered(); await gate; return execute.apply(this, args) }
  f.subject.draft.value.title = 'Older pending panel title'
  const pending = f.subject.mutate('apply'); await started
  steer(f); const newer = f.snapshot(); release(); await pending
  f.studio.executeCommand = execute
  assert.deepEqual(f.snapshot(), newer); assert.equal(f.events.length, 0)
  assert.equal(f.subject.status.value, ''); assert.equal(f.subject.stale.value, true)
  assert.equal(f.subject.draft.value.title, 'Older pending panel title'); assert.equal(f.subject.busy.value, false)
})

test('closing from the real publication observer refuses the late UI receipt without reopening or emitting applied', async () => {
  const f = setup({ existing: true }); await f.ready()
  const before = f.snapshot()
  f.subject.draft.value.title = 'Published before close'
  f.studio.events.addEvent('CommandExecuted', event => {
    if (event.id === 'sheet.command.configure-pivot-chart' && event.unitId === ids.unit) f.subject.close()
  })
  await f.subject.mutate('apply'); await vue.nextTick()
  const after = f.snapshot()
  assert.equal(f.props.open, false); assert.equal(f.subject.status.value, ''); assert.equal(f.events.length, 0)
  assert.equal(after.revision, before.revision + 1); assert.equal(after.undo, before.undo + 1)
  assert.equal(after.workbook.charts.find(chart => chart.id === ids.linked).title, 'Published before close')
})
