// Deferred shared command/owner/output authorization contracts. No execution.
import assert from 'node:assert/strict'
import { onTestFinished, test } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FOffice } from '../src/api/facade.ts'
import { createBlankDocument } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { DOCUMENT_PRINT_COMMAND } from '../src/features/document/printing/document-print-task.ts'

const rule = (id, action, scope = 'document', targetId) => ({ id, action, scope, ...(targetId ? { targetId } : {}), effect: 'deny', userIds: ['reader'] })
function fixture(t, rules = []) {
  const model = createBlankDocument(); model.id = 'document-print-shared'; model.permissionRules = rules
  const studio = new OfficeStudio({ document: model, currentUserId: 'reader', permissionAdminUserId: 'admin' }), api = FOffice.newAPI(studio)
  api.setActiveKind('document'); onTestFinished(() => studio.dispose())
  return { studio, api, doc: api.getActiveDocument(), model: () => studio.getDocumentModel(model.id) }
}
test('headless print returns false and a mounted document receives one request without content history', t => {
  const { studio, doc, model } = fixture(t), before = cloneModel(model()), history = cloneModel(studio.editor.history.units[doc.id])
  assert.equal(doc.print(), false)
  const requests = [], binding = doc.bindPrintEditor({ open(settings) { requests.push(settings); return true } }); onTestFinished(() => binding.dispose())
  assert.equal(doc.print({ scope: 'current', color: 'grayscale' }), true)
  assert.equal(doc.print({ scope: 'custom', pageRanges: '1,3-5', reverse: true }), true)
  assert.deepEqual(requests, [{ scope: 'current', color: 'grayscale' }, { scope: 'custom', pageRanges: '1,3-5', reverse: true }])
  assert.deepEqual(model(), before); assert.deepEqual(studio.editor.history.units[doc.id], history)
})
test('document edit denial permits printing while print and export denials remain independent', t => {
  const state = fixture(t, [rule('readonly', 'edit'), rule('no-export', 'export')])
  assert.deepEqual(state.doc.getOutputPermissions(), { print: true, export: false }); state.doc.assertCanPrint(); assert.throws(() => state.doc.assertCanExport(), /export permission denied/)
  const binding = state.doc.bindPrintEditor({ open() { return true } }); onTestFinished(() => binding.dispose()); assert.equal(state.doc.print(), true)
})
test('document-level print denial rejects before opening a bound owner', t => {
  const state = fixture(t, [rule('no-print', 'print')]); let opened = 0
  const binding = state.doc.bindPrintEditor({ open() { opened++; return true } }); onTestFinished(() => binding.dispose())
  assert.throws(() => state.doc.print(), /print permission denied/); assert.equal(opened, 0); state.doc.assertCanExport()
})
test('export checks hidden and auxiliary content view scopes even when the export action itself is allowed', t => {
  const state = fixture(t); state.model().permissionRules = [rule('hidden-paragraph', 'view', 'paragraph', state.model().blocks[0].id)]
  assert.equal(state.doc.getOutputPermissions().export, true); assert.throws(() => state.doc.assertCanExport(), /view permission denied/)
})
test('before-command cancellation and parameter mutation never dispatch a print request', t => {
  const state = fixture(t); let opened = 0
  const binding = state.doc.bindPrintEditor({ open() { opened++; return true } }); onTestFinished(() => binding.dispose())
  let cancel = true
  state.api.addEvent(state.api.Event.BeforeCommandExecute, event => { if (event.id === DOCUMENT_PRINT_COMMAND) {
    if (cancel) event.cancel = true; else event.params.settings.copies = 2
  } })
  assert.equal(state.doc.print(), false); cancel = false
  assert.throws(() => state.doc.print({ copies: 1 }), /已更改/); assert.equal(opened, 0)
})
test('an accessor or invalid partial print setting fails before reading getters or reaching an owner', t => {
  const state = fixture(t); let reads = 0
  const settings = Object.defineProperty({}, 'copies', { enumerable: true, get() { reads++; return 2 } })
  assert.throws(() => state.doc.print(settings)); assert.equal(reads, 0)
  assert.equal(state.doc.print({ scope: 'selection' }), false)
  for (const invalid of [{ scope: 'unknown' }, { scope: 'custom', pageRanges: '1,,3' }, { copies: 0 }, { startPage: 4, endPage: 2 }, { dpr: 8 }]) assert.throws(() => state.doc.print(invalid))
})
test('before-command owner replacement does not redirect an old print request into the new editor', t => {
  const state = fixture(t); let opened = 0
  state.doc.bindPrintEditor({ open() { opened++; return true } })
  let handle
  state.api.addEvent(state.api.Event.BeforeCommandExecute, event => { if (event.id === DOCUMENT_PRINT_COMMAND) handle = state.doc.bindPrintEditor({ open() { opened++; return true } }) })
  assert.throws(() => state.doc.print(), /已更改/); assert.equal(opened, 0); handle.dispose()
})
test('replacing a document with the same ID cancels the old host and leaves no stale routing', t => {
  const state = fixture(t); let cancelled = 0, opened = 0
  const binding = state.doc.bindPrintEditor({ open() { opened++; return true }, cancel() { cancelled++ } })
  state.api.disposeUnit(state.doc.id); state.api.createDocument({ id: state.doc.id })
  assert.equal(cancelled, 1); assert.equal(state.api.getDocument(state.doc.id).print(), false); binding.dispose(); assert.equal(cancelled, 1); assert.equal(opened, 0)
})
test('owner cancellation errors are observable while all remaining owners are still released', t => {
  const state = fixture(t), peer = state.api.createDocument({ id: 'print-peer' }); let released = 0
  state.doc.bindPrintEditor({ open() { return true }, cancel() { throw Error('release failure') } })
  peer.bindPrintEditor({ open() { return true }, cancel() { released++ } })
  const errors = []; state.api.addEvent(state.api.Event.EventListenerError, event => { errors.push(event) })
  state.studio.dispose(); assert.equal(released, 1); assert.ok(errors.some(event => String(event.error).includes('文档打印编辑器释放失败')))
})
