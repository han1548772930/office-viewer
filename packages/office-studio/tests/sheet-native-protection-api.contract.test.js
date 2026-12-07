import assert from 'node:assert/strict'
import { test } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FOffice } from '../src/api/facade.ts'
import { createBlankWorkbook } from '../src/domain/model.ts'
import { WORKBOOK_WINDOW_COMMANDS } from '../src/api/workbook-native-protection-commands.ts'
import { bindImportedWorkbookViews } from '../src/domain/workbook-views.ts'
const product = { OfficeStudio, FOffice, createBlankWorkbook, WORKBOOK_WINDOW_COMMANDS }
test('native window source binds imported names once and window protection guards generic commits', async t => {
  const { studio, workbook, sheet } = runtime(t)
  const other = workbook.insertSheet('Other')
  const source = bindImportedWorkbookViews({ version: 1, sourceXml: '<bookViews><workbookView activeTab="1"/></bookViews>',
    sheetIds: [sheet.getSheetName(), 'Other'] }, [{ id: sheet.id, name: sheet.getSheetName() }, { id: other.id, name: 'Other' }])
  assert.deepEqual(source.sheetIds, [sheet.id, other.id])
  studio.commitWorkbook(workbook.id, 'import windows', candidate => { candidate.metadata = { ...candidate.metadata, nativeWorkbookViews: source } })
  await workbook.protectWindows()
  const mark = studio.editor.history.captureSavepoint(workbook.id)
  assert.throws(() => studio.commitWorkbook(workbook.id, 'resize protected window', candidate => {
    candidate.metadata.nativeWorkbookViews.sourceXml = '<bookViews><workbookView windowWidth="500"/></bookViews>'
  }), /工作簿窗口已保护/)
  assert.throws(() => studio.commitWorkbook(workbook.id, 'remove protected windows', candidate => { delete candidate.metadata.nativeWorkbookViews }), /工作簿窗口已保护/)
  assert.deepEqual(studio.editor.history.captureSavepoint(workbook.id), mark)
  sheet.getRange('A1').setValue('window protection permits content editing')
  const reopened = new product.OfficeStudio({ workbook: workbook.save() })
  t.onTestFinished(() => reopened.dispose())
  assert.deepEqual(product.FOffice.newAPI(reopened).getActiveWorkbook().save().metadata.nativeWorkbookViews, source)
  await workbook.unprotectWindows()
  studio.commitWorkbook(workbook.id, 'resize window', candidate => { candidate.metadata.nativeWorkbookViews.sourceXml = '<bookViews><workbookView windowWidth="500"/></bookViews>' })
  studio.executeCommandSync('core.command.undo')
  assert.deepEqual(workbook.save().metadata.nativeWorkbookViews, source)
})
function runtime(t, protection, nativeWorkbookProtection) {
  const model = product.createBlankWorkbook(); model.id = 'native-protection'; model.calculationMode = 'manual'
  model.sheets[0].nativeProtection = protection
  model.nativeProtection = nativeWorkbookProtection
  const studio = new product.OfficeStudio({ workbook: model }), facade = product.FOffice.newAPI(studio)
  t.onTestFinished(() => studio.dispose())
  const workbook = facade.getActiveWorkbook(), sheet = workbook.getActiveSheet()
  return { studio, workbook, sheet, facade }
}
test('workbook-window edits retain separate windows across undo, reopen and protection', async t => {
  const { studio, workbook, sheet } = runtime(t)
  const other = workbook.insertSheet('Other')
  const before = workbook.getNativeWorkbookWindows()
  const windows = [{ ...before[0], windowWidth: 11500 }, { activeSheetId: other.id, firstSheetId: sheet.id,
    windowHeight: 7200, showHorizontalScroll: false, visibility: 'visible' }]
  assert.equal(workbook.setNativeWorkbookWindows(windows), true)
  assert.deepEqual(workbook.getNativeWorkbookWindows(), windows)
  assert.equal(workbook.setNativeWorkbookWindows(windows), false)
  studio.executeCommandSync('core.command.undo')
  assert.deepEqual(workbook.getNativeWorkbookWindows(), before)
  studio.executeCommandSync('core.command.redo')
  assert.deepEqual(workbook.getNativeWorkbookWindows(), windows)
  const reopened = new product.OfficeStudio({ workbook: workbook.save() })
  t.onTestFinished(() => reopened.dispose())
  assert.deepEqual(product.FOffice.newAPI(reopened).getActiveWorkbook().getNativeWorkbookWindows(), windows)
  await workbook.protectWindows()
  const history = studio.editor.history.captureSavepoint(workbook.id)
  assert.throws(() => workbook.setNativeWorkbookWindows(before), /窗口已保护/)
  assert.deepEqual(studio.editor.history.captureSavepoint(workbook.id), history)
})

test('window commands reject reentrant parameter edits and unknown source indices before publishing', t => {
  const { studio, workbook, facade } = runtime(t)
  const original = workbook.getNativeWorkbookWindows()
  assert.throws(() => workbook.setNativeWorkbookWindows([...original, { sourceIndex: 8 }]), /来源身份/)
  const hook = facade.addEvent(facade.Event.BeforeCommandExecute, event => {
    if (event.id === product.WORKBOOK_WINDOW_COMMANDS.set) event.params.windows[0].windowWidth = 20000
  })
  assert.throws(() => workbook.setNativeWorkbookWindows([{ ...original[0], windowWidth: 10000 }]), /已改变/)
  hook.dispose()
  assert.deepEqual(workbook.getNativeWorkbookWindows(), original)
})

test('two windows share workbook commands and undo while keeping independent navigation and zoom', t => {
  const { studio, workbook, sheet } = runtime(t)
  const second = workbook.insertSheet('Second')
  const third = workbook.insertSheet('Third')
  workbook.setActiveSheet(sheet.id)
  const window = studio.createWorkbenchContext(workbook.id, { workbookWindow: { activeSheetId: second.id } })
  t.onTestFinished(() => window.dispose())
  const secondary = product.FOffice.newAPI(window).getWorkbook(workbook.id)
  assert.equal(secondary.getActiveSheet().id, second.id)
  secondary.setActiveSheet(third.id)
  assert.equal(secondary.getActiveSheet().id, third.id)
  assert.equal(workbook.getActiveSheet().id, sheet.id)
  const revision = studio.getWorkbookRevision(workbook.id)
  const mainHistory = studio.editor.history.captureSavepoint(workbook.id)
  secondary.setActiveSheet(second.id)
  secondary.setActiveSheet(third.id)
  assert.equal(studio.getWorkbookRevision(workbook.id), revision)
  assert.deepEqual(studio.editor.history.captureSavepoint(workbook.id), mainHistory)
  window.mutateWorkbook(workbook.id, 'sheet.operation.set-gridlines', 'Set gridlines', draft => {
    draft.sheets.find(item => item.id === third.id).showGridlines = false
  })
  assert.equal(studio.getWorkbookModel(workbook.id).activeSheetId, sheet.id)
  assert.equal(secondary.getActiveSheet().id, third.id)
  assert.equal(studio.getWorkbookModel(workbook.id).sheets.find(item => item.id === third.id).showGridlines, false)
  window.setSelection(workbook.id, sheet.id, { startRow: 4, endRow: 4, startColumn: 3, endColumn: 3 })
  assert.equal(window.getSelection().startRow, 4)
  assert.equal(studio.getSelection().startRow, 0)
  const mainZoom = studio.getWorksheetZoomRatio(workbook.id, sheet.id)
  window.setWorksheetZoomRatio(workbook.id, sheet.id, 1.6)
  assert.equal(window.getWorksheetZoomRatio(workbook.id, sheet.id), 1.6)
  assert.equal(studio.getWorksheetZoomRatio(workbook.id, sheet.id), mainZoom)
  secondary.getActiveSheet().getRange('A1').setValue('shared')
  assert.equal(workbook.getActiveSheet().getRange('A1').getValue(), 'shared')
  studio.undo('workbook', workbook.id)
  assert.notEqual(secondary.getActiveSheet().getRange('A1').getValue(), 'shared')
})

test('protect and unprotect commands produce real history and preserve cell locks through a public reopen', async t => {
  const { studio, workbook, sheet } = runtime(t)
  sheet.getRange('B1').setCellProtection({ locked: false, hidden: true })
  assert.equal(await sheet.protectSheet(''), true)
  assert.throws(() => sheet.getRange('A1').setValue('locked'), /锁定/)
  sheet.getRange('B1').setValue('allowed')
  assert.equal(sheet.getRange('B1').getValue(), 'allowed')
  const saved = workbook.save()
  assert.equal(saved.sheets.find(item => item.id === sheet.id).nativeProtection.flags.sheet, true)
  const reopened = new product.OfficeStudio({ workbook: saved })
  t.onTestFinished(() => reopened.dispose())
  const restored = product.FOffice.newAPI(reopened).getActiveWorkbook().getActiveSheet()
  assert.equal(restored.getNativeProtection().flags.sheet, true)
  assert.equal(restored.getRange('B1').getValue(), 'allowed')
  assert.doesNotThrow(() => restored.getRange('B1').setValue('still editable'))
  assert.throws(() => restored.getRange('A1').setValue('still locked'), /锁定/)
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

test('workbook structure protection gates sheet lifecycle and does not erase the revision verifier', async t => {
  const { studio, workbook, sheet } = runtime(t, undefined, { version: 1, flags: { revisions: true }, revisions: { legacyPasswordHash: 'FADE' } })
  const different = workbook.insertSheet('Other')
  assert.ok(different.id)
  assert.equal(await workbook.protectStructure(), true)
  assert.throws(() => studio.commitWorkbook(sheet.unitId, 'illegal rename', model => { model.sheets[0].name = 'changed' }), /工作簿结构已保护/)
  assert.throws(() => studio.commitWorkbook(sheet.unitId, 'illegal visibility', model => { model.sheets[1].visible = false }), /工作簿结构已保护/)
  sheet.getRange('A1').setValue('content still editable')
  assert.equal(sheet.getRange('A1').getValue(), 'content still editable')
  assert.equal(await workbook.unprotectStructure(), true)
  assert.equal(workbook.getNativeProtection().revisions.legacyPasswordHash, 'FADE')
  studio.executeCommandSync('core.command.undo')
  assert.equal(workbook.getNativeProtection().flags.structure, true)
  studio.executeCommandSync('core.command.redo')
  assert.equal(workbook.getNativeProtection().flags.structure, false)
})

test('structure and windows share one verifier and release it only after both locks are removed', async t => {
  const { studio, workbook } = runtime(t, undefined, { version: 1, flags: { windows: true }, workbook: { legacyPasswordHash: '83AF' } })
  const before = studio.editor.history.captureSavepoint(workbook.id)
  await assert.rejects(workbook.protectStructure('wrong'), /密码不正确/)
  assert.deepEqual(studio.editor.history.captureSavepoint(workbook.id), before)
  assert.equal(await workbook.protectStructure('password'), true)
  assert.equal(await workbook.unprotectWindows('password'), true)
  assert.equal(workbook.getNativeProtection().flags.structure, true)
  assert.equal(workbook.getNativeProtection().workbook.legacyPasswordHash, '83AF')
  assert.equal(await workbook.unprotectStructure('password'), true)
  assert.equal(workbook.getNativeProtection().workbook, undefined)
  studio.executeCommandSync('core.command.undo')
  assert.equal(workbook.getNativeProtection().workbook.legacyPasswordHash, '83AF')
})

test('revision credential is independent and target protection retains public save and history semantics', async t => {
  const { studio, workbook } = runtime(t, undefined, { version: 1, flags: { structure: true, revisions: true },
    workbook: { legacyPasswordHash: 'FADE' }, revisions: { legacyPasswordHash: '83AF' } })
  await assert.rejects(workbook.unprotectRevisions('wrong'), /修订保护密码不正确/)
  assert.equal(await workbook.unprotectRevisions('password'), true)
  assert.equal(workbook.getNativeProtection().workbook.legacyPasswordHash, 'FADE')
  assert.equal(workbook.getNativeProtection().revisions, undefined)
  assert.equal(await workbook.protectRevisions(), true)
  const saved = workbook.save(), reopened = new product.OfficeStudio({ workbook: saved })
  t.onTestFinished(() => reopened.dispose())
  assert.equal(product.FOffice.newAPI(reopened).getActiveWorkbook().getNativeProtection().flags.revisions, true)
  studio.setWorkbookProtectionPermissions(workbook.id, { manageProtect: false })
  await assert.rejects(workbook.unprotectRevisions(), /管理保护/)
})

test('editable-range configuration, locking and undo share workbook history', async t => {
  const { studio, sheet } = runtime(t)
  const rect = { startRow: 0, endRow: 1, startCol: 1, endCol: 1 }
  assert.equal(await sheet.changeNativeEditableRange({ kind: 'save', name: 'Allowed', ranges: [rect] }), true)
  assert.deepEqual(sheet.getNativeEditableRanges()[0].ranges, [rect])
  studio.executeCommandSync('core.command.undo')
  assert.deepEqual(sheet.getNativeEditableRanges(), [])
  studio.executeCommandSync('core.command.redo')
  assert.equal(sheet.getNativeEditableRanges()[0].name, 'Allowed')
  assert.equal(await sheet.protectSheet(), true)
  sheet.getRange('B1').setValue('permitted')
  assert.throws(() => sheet.getRange('A1').setValue('blocked'), /锁定/)
  await assert.rejects(sheet.changeNativeEditableRange({ kind: 'remove', name: 'Allowed' }), /撤销工作表保护/)
  assert.equal(sheet.getRange('B1').getValue(), 'permitted')
})

test('legacy unlock is session-local, leaves no history, and cannot be replaced by a permissive compatibility record', async t => {
  const model = product.createBlankWorkbook(); model.id = 'range-password'; model.calculationMode = 'manual'
  const target = model.sheets[0], rect = { startRow: 0, endRow: 0, startCol: 0, endCol: 0 }
  target.nativeProtection = { version: 1, flags: { sheet: true } }
  target.nativeEditableRanges = [{ name: 'Budget', ranges: [rect] },
    { name: 'Budget', extended: true, ranges: [rect], credential: { legacyPasswordHash: '83AF' } },
    { name: 'AclOnly', ranges: [{ ...rect, startCol: 2, endCol: 2 }], securityDescriptors: ['opaque Windows SID'] }]
  const a = new product.OfficeStudio({ workbook: model }), b = new product.OfficeStudio({ workbook: model })
  t.onTestFinished(() => { b.dispose(); a.dispose() })
  const first = product.FOffice.newAPI(a).getActiveWorkbook().getActiveSheet()
  const second = product.FOffice.newAPI(b).getActiveWorkbook().getActiveSheet()
  assert.throws(() => first.getRange('A1').setValue('locked'), /锁定/)
  const before = a.editor.history.captureSavepoint(first.unitId)
  await assert.rejects(first.unlockNativeEditableRange('Budget', 'wrong'), /密码不正确/)
  assert.equal(await first.unlockNativeEditableRange('Budget', 'password'), true)
  assert.deepEqual(a.editor.history.captureSavepoint(first.unitId), before)
  first.getRange('A1').setValue('first value')
  first.getRange('A1').setValue('second value')
  assert.equal(first.getRange('A1').getValue(), 'second value')
  assert.throws(() => first.getRange('C1').setValue('opaque rights'), /锁定/)
  assert.throws(() => second.getRange('A1').setValue('other instance'), /锁定/)
  assert.equal(await first.unprotectSheet(), true)
  assert.equal(await first.protectSheet(), true)
  assert.throws(() => first.getRange('A1').setValue('reprotected'), /锁定/)
})


test('only the instance host can map an imported Windows identity; changing the user revokes the grant', t => {
  const model = product.createBlankWorkbook(); model.id = 'identity-range'; model.calculationMode = 'manual'
  const rect = { startRow: 0, endRow: 0, startCol: 2, endCol: 2 }
  model.sheets[0].nativeProtection = { version: 1, flags: { sheet: true } }
  model.sheets[0].nativeEditableRanges = [{ name: 'Finance', ranges: [rect], securityDescriptors: ['opaque-sid'] }]
  const decisions = []
  const mapped = new product.OfficeStudio({ workbook: model, bindServerIdentityOnFirstLogin: true, nativeSheetRangeIdentityProvider: request => {
    decisions.push(request)
    return request.userId === 'local-user' && request.unitId === model.id && request.name === 'Finance' && request.securityDescriptors[0] === 'opaque-sid'
  } })
  const other = new product.OfficeStudio({ workbook: model, currentUserId: 'local-user' })
  t.onTestFinished(() => { mapped.dispose(); other.dispose() })
  const sheet = product.FOffice.newAPI(mapped).getActiveWorkbook().getActiveSheet()
  const outside = product.FOffice.newAPI(other).getActiveWorkbook().getActiveSheet()
  sheet.getRange('C1').setValue('authorized'); assert.equal(sheet.getRange('C1').getValue(), 'authorized')
  assert.ok(decisions.some(request => Object.isFrozen(request.securityDescriptors) && Object.isFrozen(request.ranges[0])))
  assert.throws(() => outside.getRange('C1').setValue('blocked'), /锁定/)
  assert.equal(mapped.bindAuthenticatedServerIdentity('someone-else'), true)
  assert.throws(() => sheet.getRange('C1').setValue('blocked'), /锁定/)
  assert.equal(sheet.getRange('C1').getValue(), 'authorized')
})
