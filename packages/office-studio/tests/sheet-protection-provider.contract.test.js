import assert from 'node:assert/strict'
import { afterAll, beforeAll, test } from 'vitest'
import { createServer } from 'vite'

// Shared authorization lifecycle drafts; service concurrency is verified separately.
let server, sdk, captureSheetProtectionUiHost
beforeAll(async () => {
  server = await createServer({ server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' })
  sdk = await server.ssrLoadModule('/packages/office-studio/src/index.ts')
  ;({ captureSheetProtectionUiHost } = await server.ssrLoadModule('/packages/office-studio/src/components/spreadsheet/sheet-protection-ui-host.ts'))
}, 60_000)
afterAll(async () => { await server?.close() })
function runtime(t) {
  const workbook = sdk.createBlankWorkbook(), studio = new sdk.OfficeStudio({ workbook, currentUserId: 'owner', permissionAdminUserId: 'owner' })
  t.onTestFinished(() => studio.dispose())
  const book = sdk.FOffice.newAPI(studio).getActiveWorkbook(), sheet = book.getActiveSheet(), id = book.getId()
  return { studio, book, sheet, id, capture: () => captureSheetProtectionUiHost({ studio: () => studio,
    workbookId: () => id, sheetId: () => sheet.getSheetId(), active: () => true }) }
}

test('host preferences cannot elevate service-denied protection capabilities and changes revoke old panels', t => {
  const h = runtime(t); let policy = { createProtect: false, manageProtect: true, generation: 1 }
  const owner = h.studio.registerProtectionPermissionProvider(h.id, () => policy)
  h.book.setProtectionPermissions({ createProtect: true, manageProtect: true })
  assert.deepEqual(h.book.getProtectionPermissions(), { createProtect: false, manageProtect: true })
  assert.throws(() => h.sheet.setRangeProtection('B2', { description: 'Denied', editState: 'onlyMe', viewState: 'othersCanView', allowedUserIds: [] }), /新建保护/)
  const host = h.capture(), generation = h.studio.getWorkbookProtectionPermissionGeneration(h.id)
  policy = { createProtect: true, manageProtect: false, generation: 2 }; h.studio.notifyContentReadPermissionChanged(h.id)
  assert.equal(host.current(), false); assert.ok(h.studio.getWorkbookProtectionPermissionGeneration(h.id) > generation)
  assert.deepEqual(h.book.getProtectionPermissions(), { createProtect: true, manageProtect: false })
  h.book.setProtectionPermissions({ createProtect: false }); assert.equal(h.book.getProtectionPermissions().createProtect, false)
  owner.dispose(); owner.dispose(); assert.deepEqual(h.book.getProtectionPermissions(), { createProtect: false, manageProtect: true })
})

test('multiple registrations own independent lifetimes, and invalid providers roll back their registration', t => {
  const h = runtime(t), provider = () => ({ createProtect: false, manageProtect: false, generation: 0 })
  const first = h.studio.registerProtectionPermissionProvider(h.id, provider), second = h.studio.registerProtectionPermissionProvider(h.id, provider)
  first.dispose(); assert.deepEqual(h.book.getProtectionPermissions(), { createProtect: false, manageProtect: false })
  second.dispose(); assert.deepEqual(h.book.getProtectionPermissions(), { createProtect: true, manageProtect: true })
  for (const policy of [null, { createProtect: true, manageProtect: 'yes' }, { createProtect: true, manageProtect: true, generation: -1 }]) {
    assert.throws(() => h.studio.registerProtectionPermissionProvider(h.id, () => policy), /无效能力/)
    assert.deepEqual(h.book.getProtectionPermissions(), { createProtect: true, manageProtect: true })
  }
  assert.throws(() => h.studio.registerProtectionPermissionProvider('missing', provider), /Workbook not found/)
})
