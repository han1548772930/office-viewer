import assert from 'node:assert/strict'
import { resolve } from 'node:path'
import { afterAll, beforeAll, test } from 'vitest'
import { createServer } from 'vite'

let server
let apiModule

beforeAll(async () => {
  server = await createServer({
    configFile: resolve(process.cwd(), 'vite.config.ts'),
    root: process.cwd(),
    server: { middlewareMode: true, hmr: false, watch: null },
    appType: 'custom',
    logLevel: 'error',
  })
  apiModule = await server.ssrLoadModule('/packages/office-studio/src/index.ts')
})

afterAll(async () => { await server?.close() })

test('sparkline panel captures the selected cell, group, workbook and host across BeforeCommandExecute', () => {
  const studio = new apiModule.OfficeStudio()
  const book = apiModule.FOffice.newAPI(studio).createWorkbook({ sheets: [{ id: 'one', name: 'One' }, { id: 'two', name: 'Two' }] })
  const calls = [], unitId = book.getId(), id = apiModule.SHEET_SPARKLINE_OPEN_PANEL
  let selection = 'G5', focus = ''
  const bind = name => apiModule.bindSheetSparklineUiHost(studio, unitId, { id: name, active: () => true,
    focused: () => focus === name, selectionKey: () => selection, canOpen: () => true,
    open(command, input) { calls.push([name, command, input.primary, input.groupId]); return true } })
  const first = bind('first'), second = bind('second')
  const input = { range: { startRow: 0, endRow: 4, startColumn: 6, endColumn: 6 },
    primary: { actualRow: 4, actualColumn: 6 }, groupId: 'south', subUnitId: 'one' }
  const before = (fn, run) => {
    const listener = studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === id) fn(event) })
    try { return run() } finally { listener.dispose() }
  }
  try {
    assert.equal(book.openSparklinePanel(input), false)
    focus = 'first'
    assert.equal(book.openSparklinePanel(input), true)
    assert.equal(book.openSparklineSelector({ hostId: 'second' }), true)
    assert.equal(book.openSparklinePanel({ ...input, subUnitId: 'two' }), false)
    assert.throws(() => book.openSparklinePanel({ ...input, ranges: [input.range] }), TypeError)
    assert.throws(() => book.openSparklinePanel({ ...input, primary: { get actualRow() { throw Error('getter ran') } } }), TypeError)
    assert.throws(() => before(() => { selection = 'G1' }, () => book.openSparklinePanel(input)), /更改/)
    assert.throws(() => before(() => { input.primary.actualRow-- }, () => book.openSparklinePanel(input)), /更改/)
    assert.equal(before(event => { event.cancel = true }, () => book.openSparklinePanel(input)), false)
    assert.equal(calls.length, 2)
    assert.deepEqual(calls.map(([host, command]) => [host, command]), [['first', id], ['second', apiModule.SHEET_SPARKLINE_OPEN_SELECTOR]])
    first.dispose()
    assert.equal(book.openSparklineSelector({ hostId: 'first' }), false)
    assert.equal(book.openSparklineSelector({ hostId: 'second' }), true)
    second.dispose()
    assert.throws(() => studio.executeCommandSync(id, { unitId }), /Unknown command/)
  } finally { first.dispose(); second.dispose(); studio.dispose() }
})

test('sparkline anchor cannot switch groups or select a member outside the target range', async () => {
  const { resolveSparklinePanelAnchor } = await server.ssrLoadModule('/packages/office-studio/src/features/sparkline/sparkline-panel-state.ts')
  const snapshot = { selectedGroups: [
    { groupId: 'north', selectedAddresses: ['G1'], members: [{ address: 'G1' }] },
    { groupId: 'south', selectedAddresses: ['G5'], members: [{ address: 'G4' }, { address: 'G5' }] },
  ] }
  assert.deepEqual(resolveSparklinePanelAnchor(snapshot, undefined, 'south'), { groupId: 'south', primary: 'G5' })
  assert.deepEqual(resolveSparklinePanelAnchor(snapshot, 'G5'), { groupId: 'south', primary: 'G5' })
  assert.equal(resolveSparklinePanelAnchor(snapshot, 'G4', 'south'), undefined)
  assert.equal(resolveSparklinePanelAnchor(snapshot, 'G1', 'south'), undefined)
  snapshot.selectedGroups.pop()
  assert.equal(resolveSparklinePanelAnchor(snapshot, 'G5', 'south'), undefined)
})
