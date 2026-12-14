import assert from 'node:assert/strict'
import { afterAll, beforeAll, test } from 'vitest'
import { createServer } from 'vite'

// Deferred API/transaction drafts. They are not server, Office or browser acceptance.
let server, sdk, captureSheetProtectionUiHost
beforeAll(async () => {
  server = await createServer({ server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' })
  sdk = await server.ssrLoadModule('/packages/office-studio/src/index.ts')
  ;({ captureSheetProtectionUiHost } = await server.ssrLoadModule('/packages/office-studio/src/components/spreadsheet/sheet-protection-ui-host.ts'))
}, 60_000)
afterAll(async () => { await server?.close() })
const range = (row, col = 0) => ({ startRow: row, endRow: row, startCol: col, endCol: col })
const draft = ranges => ({ ranges, description: 'Budget', editState: 'onlyMe', viewState: 'othersCanView', allowedUserIds: [] })
function runtime(t) {
  const workbook = sdk.createBlankWorkbook(); workbook.id = 'protection-api'; workbook.calculationMode = 'manual'
  workbook.sheets[0].cells['0:0'] = sdk.createCell(0, 0, 'kept')
  const studio = new sdk.OfficeStudio({ workbook, currentUserId: 'owner', permissionAdminUserId: 'owner' })
  t.onTestFinished(() => studio.dispose())
  const api = sdk.FOffice.newAPI(studio), book = api.getActiveWorkbook(), sheet = book.getActiveSheet()
  const context = { studio: () => studio, workbookId: () => book.getId(), sheetId: () => sheet.getSheetId(), active: () => true }
  return { studio, api, book, sheet, capture: () => captureSheetProtectionUiHost(context),
    model: () => studio.getWorkbookModel(book.getId()), rules: () => sheet.getRangeProtectionRules(),
    depth: () => studio.editor.history.units[book.getId()]?.undo.length ?? 0 }
}

test('multi-area Facade protection preserves gaps, identity and one history transaction through public reopening', t => {
  const h = runtime(t), ranges = [range(0), range(4, 4)], added = h.sheet.setRangeProtectionRanges(ranges, draft(ranges))
  assert.deepEqual(h.rules()[0].ranges, ranges); assert.equal(h.depth(), 1)
  assert.equal(h.model().sheets[0].cells['0:0'].value, 'kept')
  const edited = { ...added, ranges: [range(1), range(5, 5)], description: 'Moved' }
  assert.equal(h.studio.executeCommandSync('sheet.command.set-range-protection', { unitId: h.book.getId(), sheetId: h.sheet.getSheetId(), rule: edited }), true)
  assert.equal(h.rules()[0].id, added.id); assert.equal(h.rules()[0].permissionId, added.permissionId); assert.equal(h.depth(), 2)
  h.book.undo(); assert.deepEqual(h.rules()[0].ranges, ranges); h.book.redo(); assert.deepEqual(h.rules()[0].ranges, edited.ranges)
  const reopened = h.api.createWorkbook({ ...h.book.savePublicSnapshot(), id: 'protection-api-reopened' })
  const restored = reopened.getSheetBySheetId(h.sheet.getSheetId()).getRangeProtectionRules()
  assert.deepEqual(restored[0].ranges, edited.ranges); assert.equal(restored[0].permissionId, added.permissionId)
})

test('createProtect and manageProtect govern distinct operations independently from cell editing', t => {
  const h = runtime(t)
  h.book.setProtectionPermissions({ createProtect: false })
  const editable = h.sheet.getRange('A1'); assert.equal(editable.setValue('editable'), editable)
  const depth = h.depth()
  assert.throws(() => h.sheet.setRangeProtection('B2', draft([])), /新建保护/)
  assert.equal(h.rules().length, 0); assert.equal(h.depth(), depth)
  h.book.setProtectionPermissions({ createProtect: true })
  const added = h.sheet.setRangeProtection('B2', draft([]))
  h.book.setProtectionPermissions({ manageProtect: false })
  assert.throws(() => h.sheet.removeRangeProtection(added.id), /管理保护/)
  assert.throws(() => h.studio.executeCommandSync('sheet.command.set-range-protection', { unitId: h.book.getId(), sheetId: h.sheet.getSheetId(), rule: { ...added, description: 'Denied' } }), /管理保护/)
  assert.equal(h.rules()[0].description, 'Budget')
})

test('invalid or intersecting rule updates cannot commit partial protection or history', t => {
  const h = runtime(t), first = h.sheet.setRangeProtection('A1', draft([]))
  h.sheet.setRangeProtection('C3', draft([])); const before = structuredClone(h.model()), depth = h.depth()
  for (const patch of [{ ranges: [range(2, 2)] }, { ranges: [range(-1)] }, { permissionId: '' }, { ownerUserId: 'other' },
    { editState: 'designedUserCanEdit', allowedUserIds: [] }]) {
    assert.throws(() => h.studio.executeCommandSync('sheet.command.set-range-protection', { unitId: h.book.getId(), sheetId: h.sheet.getSheetId(), rule: { ...first, ...patch } }))
    assert.deepEqual(h.model(), before); assert.equal(h.depth(), depth)
  }
})

test('a retained UI host is revoked by same-ID replacement, history clearing or capability generation', t => {
  for (const kind of ['replacement', 'history', 'permission']) {
    const h = runtime(t), host = h.capture()
    if (kind === 'replacement') h.studio.editor.workbook.replace(structuredClone(h.model()))
    else if (kind === 'history') h.studio.editor.history.clear(h.book.getId())
    else h.book.setProtectionPermissions({ createProtect: false })
    const rule = { ...draft([range(1)]), id: 'stale', permissionId: 'stale-permission', ownerUserId: 'owner' }
    assert.equal(host.current(), false); assert.throws(() => host.execute('sheet.command.set-range-protection', { rule }), /已变化/)
    assert.equal(h.rules().length, 0); assert.equal(h.depth(), 0)
  }
})

test('before-command host revocation rejects the retained protection request after hooks', t => {
  const h = runtime(t), host = h.capture(), events = []
  h.studio.events.addEvent('CommandExecuted', event => { if (event.id === 'sheet.command.set-range-protection') events.push(event.id) })
  h.studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === 'sheet.command.set-range-protection') host.revoke() })
  const rule = { ...draft([range(1)]), id: 'revoked', permissionId: 'revoked-permission', ownerUserId: 'owner' }
  assert.throws(() => host.execute('sheet.command.set-range-protection', { rule }), /已变化/)
  assert.deepEqual(events, []); assert.equal(h.rules().length, 0); assert.equal(h.depth(), 0)
})

test('canceled protection save and removal preserve the rule and history', t => {
  const h = runtime(t), first = h.sheet.setRangeProtection('B2', draft([])), before = structuredClone(h.model()), depth = h.depth()
  h.studio.events.addEvent('BeforeCommandExecute', event => {
    if (event.id === 'sheet.command.set-range-protection' || event.id === 'sheet.command.remove-range-protection') event.cancel = true
  })
  assert.equal(h.capture().execute('sheet.command.set-range-protection', { rule: { ...first, description: 'Canceled' } }), false)
  assert.equal(h.capture().execute('sheet.command.remove-range-protection', { ruleId: first.id }), false)
  assert.deepEqual(h.model(), before); assert.equal(h.depth(), depth)
})

test('another allowed cell editor cannot modify ownership, ranges or removal through generic mutations', t => {
  const h = runtime(t), original = structuredClone(h.model())
  original.sheets[0].rangeProtectionRules = [{ ...draft([range(0)]), id: 'foreign', permissionId: 'foreign-permission',
    ownerUserId: 'other', editState: 'designedUserCanEdit', allowedUserIds: ['owner'] }]
  h.studio.editor.workbook.replace(original)
  for (const modify of [model => { model.sheets[0].rangeProtectionRules[0].ownerUserId = 'owner' },
    model => { model.sheets[0].rangeProtectionRules[0].ranges = [range(4)] }, model => { model.sheets[0].rangeProtectionRules = [] }]) {
    assert.throws(() => h.studio.commitWorkbook(h.book.getId(), 'unauthorized protection', modify), /创建者/)
    assert.deepEqual(h.model(), original)
  }
})

const wholeRule = () => ({ id: 'whole', permissionId: 'all-grant', unitType: 'worksheet', ownerUserId: 'owner',
  description: 'All', editState: 'designedUserCanEdit', allowedUserIds: ['writer'], viewState: 'othersCanView' })

test('history checks both capabilities on the same live sheet during protection conversion', async () => {
  const { assertWorkbookProtectionCapabilityChanges } = await server.ssrLoadModule(
    '/packages/office-studio/src/features/sheet-protection/sheet-protection-command-context.ts')
  const calls = []
  const api = { assertCanCreateProtection: (...ids) => calls.push(['create', ...ids]),
    assertCanManageProtection: (...ids) => calls.push(['manage', ...ids]) }
  const rangeSheet = { id: 'private', rangeProtectionRules: [{ ...draft([range(0)]), id: 'rule' }] }
  const wholeSheet = { id: 'private', worksheetProtection: { id: 'whole', editState: 'onlyMe' } }
  const model = sheet => ({ id: 'book', sheets: sheet ? [sheet] : [] })
  assertWorkbookProtectionCapabilityChanges(api, model(rangeSheet), model(wholeSheet))
  assert.deepEqual(calls.splice(0), [['manage', 'book', 'private'], ['create', 'book', 'private']])
  assertWorkbookProtectionCapabilityChanges(api, model(wholeSheet), model(rangeSheet))
  assert.deepEqual(calls.splice(0), [['create', 'book', 'private'], ['manage', 'book', 'private']])
  assertWorkbookProtectionCapabilityChanges(api, model(), model(rangeSheet))
  assert.deepEqual(calls, [['create', 'book', undefined]])
  api.assertCanManageProtection = (_, id) => { if (id === 'private') throw new Error('restricted') }
  assert.throws(() => assertWorkbookProtectionCapabilityChanges(api, model(rangeSheet), model(wholeSheet)), /restricted/)
})

test('range and worksheet conversion publish grant and scope in one history step in each direction', t => {
  const h = runtime(t), old = h.sheet.setRangeProtection('A1', draft([])), whole = wholeRule(), depth = h.depth()
  assert.equal(h.sheet.setProtection(whole, old), true)
  assert.deepEqual(h.rules(), []); assert.equal(h.depth(), depth + 1)
  const current = () => h.model().sheets[0].worksheetProtection
  assert.deepEqual(current(), whole)
  whole.allowedUserIds.push('unrelated'); assert.deepEqual(current().allowedUserIds, ['writer'])
  h.book.undo(); assert.equal(current(), undefined); assert.equal(h.rules()[0].permissionId, old.permissionId)
  h.book.redo(); assert.deepEqual(current(), wholeRule()); assert.equal(h.rules().length, 0)
  const narrowed = { ...old, id: 'narrowed', permissionId: 'new-grant', ranges: [range(1), range(4)] }
  assert.equal(h.capture().execute(sdk.SHEET_SET_PROTECTION_COMMAND, { rule: narrowed, oldRule: wholeRule() }), true)
  assert.equal(current(), undefined); assert.deepEqual(h.rules()[0].ranges, narrowed.ranges)
  h.book.undo(); assert.deepEqual(current(), wholeRule()); assert.equal(h.rules().length, 0)
  h.book.redo(); assert.equal(current(), undefined); assert.equal(h.rules()[0].permissionId, 'new-grant')
  const reopened = h.api.createWorkbook({ ...h.book.savePublicSnapshot(), id: 'converted-snapshot' })
  assert.deepEqual(reopened.getSheetBySheetId(h.sheet.getSheetId()).getRangeProtectionRules()[0].ranges, narrowed.ranges)
})

test('conversion is atomic for stale rules, overlapping scopes and revoked permissions', t => {
  const h = runtime(t), old = h.sheet.setRangeProtection('A1', draft([])), whole = wholeRule()
  const target = { sheetId: h.sheet.getSheetId(), unitId: h.book.getId(), rule: whole, oldRule: old,
    expectedPermissionGeneration: h.studio.getWorkbookProtectionPermissionGeneration(h.book.getId()) }
  assert.throws(() => h.sheet.setProtection(whole, { ...old, permissionId: 'stale' }))
  assert.throws(() => h.sheet.setProtection({ ...whole, ownerUserId: 'other' }, old))
  for (const cap of ['createProtect', 'manageProtect']) {
    h.book.setProtectionPermissions({ [cap]: false })
    assert.throws(() => h.sheet.setProtection(whole, old))
    h.book.setProtectionPermissions({ [cap]: true })
  }
  assert.throws(() => h.studio.executeCommandSync(sdk.SHEET_SET_PROTECTION_COMMAND, target))
  h.sheet.setRangeProtection('C3', draft([]))
  const depth = h.depth(), snapshot = structuredClone(h.model())
  assert.throws(() => h.sheet.setProtection(whole, old))
  assert.equal(h.depth(), depth); assert.deepEqual(h.model(), snapshot)
})
