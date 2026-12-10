import assert from 'node:assert/strict'
import { test } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FOffice } from '../src/api/facade.ts'
import { OPEN_FEATURE_SEARCH as search, TOGGLE_SHORTCUT_PANEL as panel, workbenchUiShortcut } from '../src/platform/ribbon/workbench-operations.ts'

test('shared Ribbon shortcuts use the same virtual key as Univer and ignore composition', () => {
  const key = (keyCode, shiftKey, extra) => workbenchUiShortcut({ keyCode, key: 'Unidentified', ctrlKey: true, metaKey: false, shiftKey, ...extra })
  assert.equal(key(80, true), search)
  assert.equal(key(220, false), panel)
  assert.equal(key(81, true, { code: 'KeyP', key: 'p' }), undefined)
  assert.equal(key(80, true, { isComposing: true }), undefined)
})

test('two mirrors of one PDF keep explicit requests local and never dispatch to a replacement mount', t => {
  const studio = new OfficeStudio(), api = FOffice.newAPI(studio), pdf = api.createPdf(), id = pdf.getId()
  t.onTestFinished(() => studio.dispose())
  const host = studio.workbenchUiHost(id), calls = []
  let focus
  const mount = name => host.bind(cmd => { calls.push([name, cmd]); return true }, { current: () => true, focused: () => focus === name })
  const a = mount('a'), b = mount('b')
  assert.equal(api.executeCommandSync(search, undefined), false)
  focus = 'a'
  assert.equal(api.executeCommandSync(search, undefined), true)
  assert.equal(b.execute(panel), true)
  const guard = api.addEvent(api.Event.BeforeCommandExecute, event => {
    if (event.id === search) { b.dispose(); mount('new') }
  })
  assert.throws(() => b.execute(search), { name: 'AbortError' })
  guard.dispose()
  assert.equal(b.execute(panel), false)
  assert.equal(a.execute(panel), true)
  assert.deepEqual(calls, [['a', search], ['b', panel], ['a', panel]])
})

test('default unit, active-PDF locks and embedded Sheets dispatch remain separate', t => {
  const studio = new OfficeStudio(), office = FOffice.newAPI(studio), bookId = studio.activeWorkbookId
  const ctx = studio.createWorkbenchContext(bookId)
  t.onTestFinished(() => { ctx.dispose(); studio.dispose() })
  const pdf = office.createPdf(), id = pdf.getId(), calls = []
  studio.workbenchUiHost(id).bind(cmd => { calls.push(['pdf', cmd]); return true })
  ctx.workbenchUiHost(bookId).bind(cmd => { calls.push(['sheet', cmd]); return true })
  const lock = studio.acquireCommandLock([panel], { id: 'pdf-test', message: 'PDF panel locked' }, { unitId: id })
  assert.throws(() => office.executeCommandSync(panel, undefined), /PDF panel locked/)
  assert.equal(ctx.executeCommandSync(panel, undefined), true)
  lock.dispose()
  assert.equal(office.executeCommandSync(panel, undefined), true)
  studio.setActiveKind('workbook')
  assert.equal(office.executeCommandSync(panel, { unitId: id }), false)
  assert.deepEqual(calls, [['sheet', panel], ['pdf', panel]])
})
