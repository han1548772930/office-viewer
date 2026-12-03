import assert from 'node:assert/strict'
import { resolve } from 'node:path'
import { afterAll, beforeAll, onTestFinished, test } from 'vitest'
import { createServer } from 'vite'
import { connectionFixtureIds as ids, slicerConnectionsWorkbook } from './fixtures/slicer-connections-fixture.js'

let server, api, owners
beforeAll(async () => {
  server = await createServer({ configFile: resolve(process.cwd(), 'vite.config.ts'), root: process.cwd(),
    server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' })
  ;[api, owners] = await Promise.all([
    server.ssrLoadModule('/packages/office-studio/src/index.ts'),
    server.ssrLoadModule('/packages/office-studio/src/features/pivot/services/pivot-table-panel-host.ts'),
  ])
})
afterAll(async () => { await server?.close() })

function setup() {
  const studio = new api.OfficeStudio({ workbook: slicerConnectionsWorkbook(), currentUserId: 'local-user' })
  onTestFinished(() => studio.dispose())
  const book = api.FOffice.newAPI(studio).getActiveWorkbook()
  const owner = () => owners.capturePivotTablePanelOwner({ studio: () => studio, workbookId: () => ids.unit,
    sheetId: () => ids.host, active: () => true, standalone: () => undefined })
  const command = (lease, id = 'sheet.command.update-slicer-settings', payload = { patch: {} }) => ({ id,
    input: { ...lease.context(), unitId: ids.unit, hostSheetId: ids.host, slicerId: ids.slicer, ...payload } })
  const snapshot = () => ({ model: structuredClone(studio.getWorkbookModel(ids.unit)), revision: studio.getWorkbookRevision(ids.unit),
    history: structuredClone(studio.editor.history.captureSavepoint(ids.unit)),
    undo: studio.editor.history.units[ids.unit].undo.length, redo: studio.editor.history.units[ids.unit].redo.length })
  return { studio, book, owner, command, snapshot }
}

test('an admitted Slicer settings no-op has an exact domain receipt and creates no content or history', async () => {
  const f = setup(), lease = f.owner(), command = f.command(lease), before = f.snapshot(), events = []
  f.studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === command.id) events.push('command') })
  f.studio.events.addEvent('BeforeSlicerChange', event => { if (event.commandId === command.id) {
    assert.equal(event.unitId, ids.unit); assert.equal(event.hostSheetId, ids.host); assert.equal(event.slicerId, ids.slicer)
    events.push('domain')
  } })
  f.studio.events.addEvent('CommandExecuted', event => { if (event.id === command.id) events.push('executed') })
  f.studio.events.addEvent('ContentChanged', () => events.push('content'))
  assert.equal(await lease.execute(command), true); assert.equal(lease.changed(), false); assert.equal(lease.current(), true)
  assert.deepEqual(events, ['command', 'domain', 'executed']); assert.deepEqual(f.snapshot(), before)
})

test('an admitted false-result filter no-op is accepted only after the real Slicer domain has executed', async () => {
  const f = setup()
  await f.book.getSlicer(ids.slicer).clearFilter()
  const lease = f.owner(), command = f.command(lease, 'sheet.command.clear-slicer-filter', {}), before = f.snapshot(), receipts = []
  f.studio.events.addEvent('BeforeSlicerChange', event => receipts.push(event))
  assert.equal(await lease.execute(command), true); assert.equal(lease.changed(), false)
  assert.equal(receipts.length, 1); assert.equal(receipts[0].slicerId, ids.slicer); assert.deepEqual(f.snapshot(), before)
})

test('an incompatible connection rejected before domain admission cannot acknowledge the panel command', async () => {
  const f = setup(), lease = f.owner(), before = f.snapshot(), domains = [], executions = []
  f.studio.events.addEvent('BeforeSlicerChange', event => domains.push(event))
  f.studio.events.addEvent('CommandExecuted', event => executions.push(event))
  const command = f.command(lease, 'sheet.command.set-slicer-connections', {
    connections: { pivotTables: [{ subUnitId: ids.host, pivotTableId: ids.incompatible }], ownedPivotCharts: [] },
  })
  assert.equal(await lease.execute(command), false); assert.equal(lease.changed(), false)
  assert.equal(domains.length, 0); assert.equal(executions.length, 1); assert.deepEqual(f.snapshot(), before)
})

test('a wrong control type refused after Slicer admission is not an accepted settings no-op', async () => {
  const f = setup(), lease = f.owner(), command = f.command(lease, 'sheet.command.update-timeline-settings'), before = f.snapshot(), domains = []
  f.studio.events.addEvent('BeforeSlicerChange', event => domains.push(event))
  assert.equal(await lease.execute(command), false); assert.equal(domains.length, 1); assert.equal(lease.changed(), false)
  assert.deepEqual(f.snapshot(), before)
})

test.each(['missing', 'unitId', 'hostSheetId', 'slicerId', 'commandId'])
  ('a %s domain receipt cannot acknowledge an unchanged Slicer command', async part => {
    const f = setup(), lease = f.owner(), command = f.command(lease), before = f.snapshot(), emit = f.studio.events.emit
    f.studio.events.emit = function(name, event) {
      if (name !== 'BeforeSlicerChange') return emit.call(this, name, event)
      if (part === 'missing') return
      return emit.call(this, name, { ...event, [part]: `foreign-${part}` })
    }
    try { assert.equal(await lease.execute(command), false) }
    finally { f.studio.events.emit = emit }
    assert.equal(lease.changed(), false); assert.deepEqual(f.snapshot(), before)
  })

test('Slicer domain cancellation rejects the command and leaves the author and history intact', async () => {
  const f = setup(), lease = f.owner(), command = f.command(lease, undefined, { patch: { caption: 'Canceled caption' } }), before = f.snapshot()
  f.studio.events.addEvent('BeforeSlicerChange', event => { if (event.commandId === command.id) event.cancel = true })
  await assert.rejects(() => lease.execute(command), /Slicer change was canceled/)
  assert.equal(lease.changed(), false); assert.deepEqual(f.snapshot(), before)
})

test.each(['source', 'history', 'user', 'host', 'ui'])('a changed %s at Slicer admission rejects a stale author command', async part => {
  const f = setup(), lease = f.owner(), command = f.command(lease, undefined, { patch: { caption: 'Old caption' } })
  let uiCurrent = true, afterSteering
  f.studio.events.addEvent('BeforeSlicerChange', event => {
    if (event.commandId !== command.id) return
    if (part === 'source') f.book.getSheetBySheetId(ids.source).getRange('C2').setValue(12)
    else if (part === 'history') f.studio.editor.history.clear(ids.unit)
    else if (part === 'user') Object.defineProperty(f.studio, 'currentUserId', { value: 'peer', configurable: true })
    else if (part === 'host') f.book.setActiveSheet(ids.other)
    else uiCurrent = false
    afterSteering = f.snapshot()
  })
  await assert.rejects(() => lease.execute(command, () => uiCurrent), error => error.code === 'COMPUTE_STALE_RESULT')
  assert.deepEqual(f.snapshot(), afterSteering)
})

test('a successful Slicer publication expires its source lease while retaining its exact published receipt', async () => {
  const f = setup(), saved = JSON.parse(JSON.stringify(f.book.save())), lease = f.owner()
  const command = f.command(lease, undefined, { patch: { caption: 'Committed caption' } }), before = f.snapshot()
  assert.equal(await lease.execute(command, () => true), true)
  assert.equal(lease.current(), false); assert.equal(lease.current(true), true); assert.equal(lease.changed(), true)
  assert.equal(f.snapshot().revision, before.revision + 1); assert.equal(f.snapshot().undo, before.undo + 1)
  assert.equal(f.book.getSlicer(ids.slicer).getModel().caption, 'Committed caption')
  const after = JSON.parse(JSON.stringify(f.book.save()))
  assert.equal(lease.current(true), true)
  f.book.undo(); assert.equal(f.snapshot().model.modified, true)
  assert.deepEqual(JSON.parse(JSON.stringify(f.book.save())), saved)
  f.book.redo(); assert.equal(f.book.getSlicer(ids.slicer).getModel().caption, 'Committed caption')
  assert.deepEqual(JSON.parse(JSON.stringify(f.book.save())), after); assert.equal(lease.current(true), false)
})

test('a shallow dirty-flag replacement without the matching savepoint cannot alias a published receipt', async () => {
  const f = setup(), lease = f.owner()
  assert.equal(await lease.execute(f.command(lease, undefined, { patch: { caption: 'Saved caption' } })), true)
  const before = f.snapshot(), read = f.studio.getWorkbookModel, author = read.call(f.studio, ids.unit), alias = { ...author, modified: false }
  f.studio.getWorkbookModel = function(id) { return id === ids.unit ? alias : read.call(this, id) }
  try { assert.equal(lease.current(true), false) }
  finally { f.studio.getWorkbookModel = read }
  assert.deepEqual(f.snapshot(), before)
  f.book.save(); assert.equal(lease.current(true), true)
})

test.each(['nested content', 'history owner'])('a changed %s cannot reuse a saved publication receipt at the same revision', async part => {
  const f = setup(), lease = f.owner()
  assert.equal(await lease.execute(f.command(lease, undefined, { patch: { caption: 'Saved caption' } })), true)
  f.book.save(); assert.equal(lease.current(true), true)
  const before = f.snapshot(), read = f.studio.getWorkbookModel, history = f.studio.editor.history.units[ids.unit]
  if (part === 'nested content') {
    const author = read.call(f.studio, ids.unit), replacement = { ...author, sheets: [...author.sheets] }
    f.studio.getWorkbookModel = function(id) { return id === ids.unit ? replacement : read.call(this, id) }
  } else f.studio.editor.history.units[ids.unit] = { ...history }
  try { assert.equal(lease.current(true), false); assert.equal(lease.sameTarget(), part === 'nested content') }
  finally { f.studio.getWorkbookModel = read; f.studio.editor.history.units[ids.unit] = history }
  assert.deepEqual(f.snapshot(), before)
})
