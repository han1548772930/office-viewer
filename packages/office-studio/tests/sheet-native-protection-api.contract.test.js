import assert from 'node:assert/strict'
import { afterAll, beforeAll, test } from 'vitest'
import { createServer } from 'vite'

let server, product
beforeAll(async () => {
  server = await createServer({ server: { middlewareMode: true, hmr: false, watch: null }, appType: 'custom', logLevel: 'error' })
  product = await server.ssrLoadModule('/packages/office-studio/src/index.ts')
})
afterAll(async () => { await server?.close() })
function runtime(t, protection) {
  const model = product.createBlankWorkbook(); model.id = 'native-protection'; model.calculationMode = 'manual'
  model.sheets[0].nativeProtection = protection
  const studio = new product.OfficeStudio({ workbook: model }), facade = product.FOffice.newAPI(studio)
  t.onTestFinished(() => studio.dispose())
  const workbook = facade.getActiveWorkbook(), sheet = workbook.getActiveSheet()
  return { studio, workbook, sheet, facade }
}
test('protect and unprotect commands produce real history and preserve cell locks through a public reopen', async t => {
  const { studio, workbook, sheet } = runtime(t)
  sheet.getRange('B1').setCellProtection({ locked: false, hidden: true })
  assert.equal(await sheet.protectSheet(''), true)
  assert.throws(() => sheet.getRange('A1').setValue('locked'), /锁定/)
  sheet.getRange('B1').setValue('allowed')
  assert.equal(sheet.getRange('B1').getValue(), 'allowed')
  const saved = workbook.save()
  assert.equal(saved.sheets[sheet.id].nativeProtection.flags.sheet, true)
  assert.equal(await sheet.unprotectSheet(''), true)
  studio.executeCommandSync('core.command.undo')
  assert.equal(sheet.getNativeProtection().flags.sheet, true)
  studio.executeCommandSync('core.command.redo')
  assert.equal(sheet.getNativeProtection(), undefined)
})
test('legacy credentials are checked before removing native protection and wrong passwords add no history', async t => {
  const { studio, sheet } = runtime(t, { version: 1, flags: { sheet: true }, legacyPasswordHash: '83AF' })
  const before = studio.editor.history.captureSavepoint(sheet.unitId)
  await assert.rejects(sheet.unprotectSheet('wrong'), /密码不正确/)
  assert.deepEqual(studio.editor.history.captureSavepoint(sheet.unitId), before)
  assert.equal(await sheet.unprotectSheet('password'), true)
  assert.equal(sheet.getNativeProtection(), undefined)
})
test('native protection uses the current user ACL and a generic commit cannot clear the verifier', async t => {
  const { studio, sheet } = runtime(t, { version: 1, flags: { sheet: true }, legacyPasswordHash: '83AF' })
  assert.throws(() => studio.commitWorkbook(sheet.unitId, 'bypass', candidate => { delete candidate.sheets[0].nativeProtection }), /原生保护命令/)
  studio.setWorkbookProtectionPermissions(sheet.unitId, { manageProtect: false })
  await assert.rejects(sheet.unprotectSheet('password'), /管理保护/)
  assert.equal(sheet.getNativeProtection().legacyPasswordHash, '83AF')
})
