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

test('slicer dialog dispatch follows explicit host or unique focus, never a replacement selection', () => {
  const studio = new apiModule.OfficeStudio(), workbook = apiModule.FOffice.newAPI(studio).createWorkbook({ sheets: [{ id: 'data', name: 'Data' }] })
  const unitId = workbook.getId(), id = apiModule.SHEET_SLICER_INSERT_DIALOG, calls = []
  let focus, selection = 'B2', allowed = true
  const bind = name => apiModule.bindSheetSlicerUiHost(studio, unitId, { id: name, active: () => true,
    focused: () => name === focus, selectionKey: () => selection, canOpen: () => allowed,
    open: control => { calls.push([name, control]); return true } })
  const a = bind('a'), b = bind('b'), params = { unitId, control: 'slicer' }
  const before = (fn, run) => {
    const listener = studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === id) fn(event) })
    try { return run() } finally { listener.dispose() }
  }
  const invoke = () => studio.executeCommandSync(id, { ...params })
  try {
    assert.equal(invoke(), false)
    assert.throws(() => before(() => { focus = 'a' }, invoke), /更改/)
    assert.equal(invoke(), true)
    assert.equal(workbook.openSlicerInsertDialog({ control: 'timeline', hostId: 'b' }), true)
    assert.equal(before(event => { event.cancel = true }, invoke), false)
    assert.throws(() => before(() => { selection = 'D1' }, invoke), /更改/)
    assert.throws(() => before(event => { event.params.control = 'timeline' }, invoke), /更改/)
    assert.throws(() => before(() => { allowed = false }, invoke), /更改/)
    assert.equal(invoke(), false)
    allowed = true
    for (const lockId of ['sheet.command.insert-slicer', 'sheet.operation.open-slicer']) {
      const lock = studio.acquireCommandLock([lockId], { id: lockId, message: '锁定' }, { unitId })
      try { assert.equal(invoke(), false) } finally { lock.dispose() }
    }
    for (const invalid of [{}, { ...params, target: {} }, { ...params, onConfirm() {} }, { control: 'invalid' }]) {
      assert.throws(() => studio.executeCommandSync(id, invalid), TypeError)
    }
    for (const stale of [{ sheetId: 'other' }, { expectedUserId: 'other' }, { expectedRevision: studio.getWorkbookRevision(unitId) + 1 }]) {
      assert.equal(studio.executeCommandSync(id, { ...params, ...stale }), false)
    }
    assert.throws(() => before(() => a.dispose(), invoke), /更改/)
    assert.equal(invoke(), true)
    assert.deepEqual(calls, [['a', 'slicer'], ['b', 'timeline'], ['b', 'slicer']])
    b.dispose()
    assert.throws(invoke, /Unknown command/)
  } finally { a.dispose(); b.dispose(); studio.dispose() }
})
