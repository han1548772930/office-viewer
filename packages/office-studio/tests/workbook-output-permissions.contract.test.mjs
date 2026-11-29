// Deferred current-user capability/target/command contracts. No claim of
// server identity, durable authorization or runtime product acceptance.
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FOffice } from '../src/api/facade.ts'
import { createBlankWorkbook } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { WORKBOOK_OUTPUT_PERMISSION_COMMAND, normalizeWorkbookOutputTargets } from '../src/features/sheet-protection/workbook-output-permissions.ts'

const lock = viewState => ({ id: 'lock', permissionId: 'permission', unitType: 'worksheet', ownerUserId: 'owner', allowedUserIds: [], editState: 'onlyMe', viewState })
function host(t, options = {}, update = () => {}) {
  const model = createBlankWorkbook(); model.id = 'output-capability'; update(model)
  const studio = new OfficeStudio({ workbook: model, currentUserId: 'reader', ...options }); t.onTestFinished(() => studio.dispose())
  return { studio, id: model.id, sheetId: model.sheets[0].id, api: FOffice.newAPI(studio) }
}

test('worksheet edit locks do not imply a print ban and print/export are independent capabilities', t => {
  const state = host(t, {}, model => { model.sheets[0].worksheetProtection = lock('othersCanView') })
  assert.throws(() => state.studio.assertCanEditWorksheet(state.id, state.sheetId), /编辑权限/)
  state.studio.assertCanPrintWorkbook(state.id); state.studio.assertCanExportWorkbook(state.id)
  state.studio.setWorkbookOutputPermissions(state.id, { print: false })
  assert.throws(() => state.studio.assertCanPrintWorkbook(state.id), /打印权限/); state.studio.assertCanExportWorkbook(state.id)
  assert.deepEqual(state.studio.getWorkbookOutputPermissions(state.id), { print: false, export: true })
})

test('host-supplied capabilities apply to the current studio user and nonadministrators cannot change them', t => {
  const state = host(t, { permissionAdminUserId: 'admin', workbookOutputPermissions: { 'output-capability': { print: false, export: false } } })
  assert.throws(() => state.studio.assertCanPrintWorkbook(state.id), /打印权限/)
  assert.throws(() => state.studio.assertCanExportWorkbook(state.id), /导出权限/)
  assert.throws(() => state.studio.setWorkbookOutputPermissions(state.id, { print: true }), /权限管理员/)
})

test('output capability never bypasses restricted worksheet/range viewing and admits an independent readable selection', t => {
  const state = host(t, {}, model => {
    model.sheets[0].rangeProtectionRules = [{ ...lock('noOneElseCanView'), ranges: [{ startRow: 5, endRow: 8, startCol: 0, endCol: 0 }] }]
  })
  state.studio.assertCanPrintWorkbook(state.id, [{ sheetId: state.sheetId, range: { startRow: 0, endRow: 2, startCol: 0, endCol: 1 } }])
  assert.throws(() => state.studio.assertCanPrintWorkbook(state.id), /查看权限/)
  assert.throws(() => state.studio.assertCanPrintWorkbook(state.id, [{ sheetId: state.sheetId, range: { startRow: 6, endRow: 6, startCol: 0, endCol: 0 } }]), /查看权限/)
})

test('default print skips hidden sheets while workbook export validates the hidden contents it actually serializes', t => {
  const state = host(t, {}, model => {
    const hidden = cloneModel(model.sheets[0]); hidden.id = 'hidden'; hidden.name = 'Hidden'; hidden.visible = false; hidden.worksheetProtection = lock('noOneElseCanView'); model.sheets.push(hidden)
  })
  state.studio.assertCanPrintWorkbook(state.id)
  assert.throws(() => state.studio.assertCanExportWorkbook(state.id), /查看权限/)
  assert.throws(() => state.studio.assertCanPrintWorkbook(state.id, [{ sheetId: 'hidden' }]), /查看权限/)
})

test('administrator operations are detached and observable without modifying content, dirty state, revision or history', t => {
  const state = host(t), book = state.api.getActiveWorkbook(), before = cloneModel(state.studio.getWorkbookModel(state.id))
  const history = cloneModel(state.studio.editor.history.units[state.id]), revision = state.studio.getWorkbookRevision(state.id), events = []
  state.api.addEvent(state.api.Event.WorkbookOutputPermissionsChanged, event => { events.push(cloneModel(event)); event.permissions.print = true })
  assert.equal(book.setOutputPermissions({ print: false }), book)
  assert.equal(book.getOutputPermissions().print, false); assert.equal(events.length, 1)
  assert.deepEqual(state.studio.getWorkbookModel(state.id), before); assert.equal(state.studio.getWorkbookRevision(state.id), revision)
  assert.deepEqual(state.studio.editor.history.units[state.id], history)
  assert.equal(state.studio.setWorkbookOutputPermissions(state.id, { print: false }), false); assert.equal(events.length, 1)
})

test('BeforeCommand cannot retarget permission parameters or overwrite a newer reentrant policy', t => {
  for (const kind of ['params', 'inner']) {
    const state = host(t); let entered = false
    state.api.addEvent(state.api.Event.BeforeCommandExecute, event => {
      if (event.id !== WORKBOOK_OUTPUT_PERMISSION_COMMAND || entered) return; entered = true
      if (kind === 'params') event.params.permissions.export = false
      else state.studio.setWorkbookOutputPermissions(state.id, { export: false })
    })
    assert.throws(() => state.studio.setWorkbookOutputPermissions(state.id, { print: false }), /输出权限或参数已改变/)
    assert.equal(state.studio.getWorkbookOutputPermissions(state.id).print, true)
    assert.equal(state.studio.getWorkbookOutputPermissions(state.id).export, kind !== 'inner')
  }
})

test('invalid targets and accessor data reject before invoking extension getters', t => {
  const state = host(t); let reads = 0
  const targets = [Object.defineProperty({ sheetId: state.sheetId }, 'range', { enumerable: true, get() { reads++; return {} } })]
  assert.throws(() => state.studio.assertCanPrintWorkbook(state.id, targets), /普通数据/); assert.equal(reads, 0)
  const array = []; Object.defineProperty(array, '0', { enumerable: true, get() { reads++; return { sheetId: state.sheetId } } }); array.length = 1
  assert.throws(() => normalizeWorkbookOutputTargets(array), /输出目标/); assert.equal(reads, 0)
  for (const invalid of [[], Array(1), [{ sheetId: state.sheetId, range: { startRow: 2, endRow: 1, startCol: 0, endCol: 0 } }], [{ sheetId: state.sheetId, range: { startRow: 0, endRow: 0, startCol: 0, endCol: 16384 } }]]) assert.throws(() => normalizeWorkbookOutputTargets(invalid))
})

test('per-unit isolation and generation survive same-id close/reopen while trusted host defaults are reapplied', t => {
  const state = host(t, { workbookOutputPermissions: { 'output-capability': { print: false } } })
  const peer = state.studio.createWorkbook({ id: 'output-peer' }), generation = state.studio.getWorkbookOutputPermissionGeneration(state.id)
  assert.equal(state.studio.getWorkbookOutputPermissions(peer.id).print, true)
  state.studio.disposeUnit(state.id); state.studio.createWorkbook({ id: state.id })
  assert.equal(state.studio.getWorkbookOutputPermissions(state.id).print, false)
  assert.ok(state.studio.getWorkbookOutputPermissionGeneration(state.id) > generation)
})

test('cancelling policy updates preserves both capability values and their generation', t => {
  const state = host(t), generation = state.studio.getWorkbookOutputPermissionGeneration(state.id)
  state.api.addEvent(state.api.Event.BeforeCommandExecute, event => { if (event.id === WORKBOOK_OUTPUT_PERMISSION_COMMAND) event.cancel = true })
  assert.throws(() => state.studio.setWorkbookOutputPermissions(state.id, { export: false }), /Command was canceled/)
  assert.deepEqual(state.studio.getWorkbookOutputPermissions(state.id), { print: true, export: true })
  assert.equal(state.studio.getWorkbookOutputPermissionGeneration(state.id), generation)
})
