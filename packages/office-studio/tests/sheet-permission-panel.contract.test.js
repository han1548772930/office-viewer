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

test('permission panel resolves one active view and freezes selection, list mode and target identity', () => {
  const studio = new apiModule.OfficeStudio()
  const workbook = apiModule.FOffice.newAPI(studio).createWorkbook({ sheets: [{ id: 'one', name: 'One' }, { id: 'two', name: 'Two' }] })
  const unitId = workbook.getId(), id = apiModule.SHEET_PERMISSION_OPEN_PANEL, calls = []
  let selection = 'B2', focus
  const bind = name => apiModule.bindSheetTabUiHost(studio, unitId, { id: name, active: () => true,
    focused: () => focus === name, permissionSelectionKey: () => selection, run: () => false,
    openPermissionPanel(request) { request.assertCurrent(); calls.push([name, request.mode, request.sheetId]); return true } })
  const first = bind('first'), second = bind('second')
  const invoke = (params = {}) => studio.executeCommandSync(id, { unitId, ...params })
  const before = (fn, run) => {
    const listener = studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === id) fn(event) })
    try { return run() } finally { listener.dispose() }
  }
  try {
    assert.equal(invoke({ showDetail: false }), false)
    focus = 'first'
    assert.equal(workbook.openPermissionPanel({ showDetail: false }), true)
    assert.equal(workbook.openPermissionPanel({ hostId: 'second', fromSheetBar: true }), true)
    assert.equal(invoke(), true)
    assert.equal(invoke({ subUnitId: 'two' }), false)
    assert.equal(invoke({ rule: { id: 'missing', permissionId: 'unknown' } }), false)
    assert.throws(() => invoke({ rule: { id: 'missing' } }), TypeError)
    assert.throws(() => invoke({ showDetail: 'yes' }), TypeError)
    assert.throws(() => before(() => { selection = 'D6' }, invoke), /更改/)
    assert.throws(() => before(event => { event.params.showDetail = false }, invoke), /更改/)
    assert.equal(before(event => { event.cancel = true }, invoke), false)
    const lock = studio.acquireCommandLock(['sheet.operation.open-range-protection'], { id: 'protection', message: '锁定' }, { unitId })
    try { assert.equal(invoke({ showDetail: false }), false) } finally { lock.dispose() }
    assert.deepEqual(calls, [['first', 'list', 'one'], ['second', 'worksheet', 'one'], ['first', 'range', 'one']])
    first.dispose(); second.dispose()
    assert.equal(invoke(), false)
  } finally { first.dispose(); second.dispose(); studio.dispose() }
})
