import assert from 'node:assert/strict'
import { resolve } from 'node:path'
import { afterAll, beforeAll, onTestFinished, test } from 'vitest'
import { createServer } from 'vite'
import { pivotChartFieldButtonsIds as ids, pivotChartFieldButtonsWorkbook } from './fixtures/pivot-chart-field-buttons-fixture.js'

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
  const studio = new api.OfficeStudio({ workbook: pivotChartFieldButtonsWorkbook(), currentUserId: 'local-user' })
  onTestFinished(() => studio.dispose())
  const owner = owners.capturePivotTablePanelOwner({ studio: () => studio, workbookId: () => ids.unit,
    sheetId: () => ids.host, active: () => true, standalone: () => undefined })
  const report = studio.getWorkbookModel(ids.unit).pivotTables.find(report => report.id === ids.primary)
  const field = report.fields.find(field => field.area === 'value')
  const command = { id: 'sheet.command.set-pivot-show-data-as', input: { ...owner.context(), unitId: ids.unit,
    hostSheetId: ids.host, pivotTableId: report.id, fieldId: field.id, showDataAs: null } }
  const snapshot = () => ({ model: structuredClone(studio.getWorkbookModel(ids.unit)), revision: studio.getWorkbookRevision(ids.unit),
    undo: studio.editor.history.units[ids.unit].undo.length, redo: studio.editor.history.units[ids.unit].redo.length })
  return { studio, owner, command, snapshot }
}

test('a real Studio no-op has an accepted command receipt without content, revision or history changes', async () => {
  const f = setup(), before = f.snapshot(), events = []
  f.studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === f.command.id) events.push('before') })
  f.studio.events.addEvent('CommandExecuted', event => { if (event.id === f.command.id) events.push('executed') })
  f.studio.events.addEvent('ContentChanged', () => events.push('content'))
  assert.equal(await f.owner.execute(f.command), true)
  assert.equal(f.owner.changed(), false); assert.equal(f.owner.current(), true)
  assert.deepEqual(events, ['before', 'executed']); assert.deepEqual(f.snapshot(), before)
})

test('BeforeCommandExecute cancellation is refused rather than accepted as an unchanged setting', async () => {
  const f = setup(), before = f.snapshot(), completed = []
  f.studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === f.command.id && event.unitId === ids.unit) event.cancel = true })
  f.studio.events.addEvent('CommandExecuted', event => completed.push(event))
  assert.equal(await f.owner.execute(f.command), false)
  assert.equal(f.owner.changed(), false); assert.deepEqual(completed, []); assert.deepEqual(f.snapshot(), before)
})

test.each(['id', 'unitId', 'params'])('a foreign completed %s cannot acknowledge this panel no-op', async part => {
  const f = setup(), before = f.snapshot(), publish = f.studio.publishObserverEvent
  f.studio.publishObserverEvent = function(name, payload, continued) {
    if (name !== 'CommandExecuted') return publish.call(this, name, payload, continued)
    return publish.call(this, name, () => {
      const event = payload()
      return part === 'id' ? { ...event, id: 'sheet.command.set-pivot-field-setting' }
        : part === 'unitId' ? { ...event, unitId: 'another-workbook' }
          : { ...event, params: { ...event.params, fieldId: 'another-value-field' } }
    }, continued)
  }
  try { assert.equal(await f.owner.execute(f.command), false) }
  finally { f.studio.publishObserverEvent = publish }
  assert.equal(f.owner.changed(), false); assert.deepEqual(f.snapshot(), before)
})

test.each(['before', 'receipt'])('a UI session lost at %s rejects a no-op and leaves its model intact', async boundary => {
  const f = setup(), before = f.snapshot(); let uiCurrent = true
  f.studio.events.addEvent(boundary === 'before' ? 'BeforeCommandExecute' : 'CommandExecuted', event => {
    if (event.id === f.command.id && event.unitId === ids.unit) uiCurrent = false
  })
  await assert.rejects(() => f.owner.execute(f.command, () => uiCurrent), error => error.code === 'COMPUTE_STALE_RESULT')
  assert.equal(f.owner.changed(), false); assert.deepEqual(f.snapshot(), before)
})

test('a revoked owner cannot accept a matching delayed command or publish into the reused panel', async () => {
  const f = setup(), before = f.snapshot(), execute = f.studio.executeCommand
  let release
  const gate = new Promise(resolveGate => { release = resolveGate })
  f.studio.executeCommand = async function(...args) { await gate; return execute.apply(this, args) }
  const promise = f.owner.execute(f.command)
  f.owner.revoke(); release()
  await assert.rejects(() => promise, error => error.code === 'COMPUTE_STALE_RESULT')
  f.studio.executeCommand = execute
  assert.deepEqual(f.snapshot(), before)
})
