import assert from 'node:assert/strict'
import { afterAll, beforeAll, test } from 'vitest'
import { createServer } from 'vite'

// Deferred: the native DOCX wire has a separate Rust roundtrip contract.
let server, OfficeStudio, FDocument, createBlankDocument, createParagraph, cloneModel, applyImportedDocumentRevisions
beforeAll(async () => {
  server = await createServer({ cacheDir: 'node_modules/.vite/oform-roles', optimizeDeps: { noDiscovery: true },
    server: { middlewareMode: true, hmr: false, ws: false }, appType: 'custom', logLevel: 'error' })
  const load = path => server.ssrLoadModule(`/packages/office-studio/src/${path}.ts`)
  ;({ OfficeStudio } = await load('api/office-studio'))
  ;({ FDocument } = await load('api/facade'))
  ;({ createBlankDocument } = await load('domain/model'))
  ;({ cloneModel } = await load('domain/serialization'))
  ;({ createParagraph } = await load('features/document/model/document-model'))
  ;({ applyImportedDocumentRevisions } = await load('parser/document-native-revisions'))
})
afterAll(async () => { await server?.close() })

const id = 'native-role-doc'
const range = (start, end = start) => ({ anchor: { blockId: 'p', offset: start }, focus: { blockId: 'p', offset: end } })
const value = document => document.getModel().contentControls[0].value
function setup(binding = { role: 'buyer' }) {
  const model = createBlankDocument(); model.id = id
  model.blocks = [{ ...createParagraph('left seed and other'), id: 'p' }]
  model.contentControls = [
    { id: 'buyer-field', type: 'text', placement: 'inline', blockId: 'p', startOffset: 5, endOffset: 9,
      value: 'seed', metadata: { nativeOformRole: binding } },
    { id: 'seller-field', type: 'text', placement: 'inline', blockId: 'p', startOffset: 14, endOffset: 19,
      value: 'other', metadata: { nativeOformRole: { role: 'seller' } } },
  ]
  applyImportedDocumentRevisions(model, { version: 1, tracking: false, revisions: [], protection: { edit: 'forms', enforcement: '1' } },
    () => assert.fail('No tracked runs in this form'))
  let roles = ['buyer']
  const studio = new OfficeStudio({ document: model, currentUserId: 'signed-in-buyer',
    resolveDocumentFormRoles: (unitId, userId) => unitId === id && userId === 'signed-in-buyer' ? roles : undefined })
  studio.activateDocument(id)
  return { studio, document: new FDocument(studio, id), changeRoles: next => { roles = next } }
}

test('ordinary input and grapheme deletion update only the field; replay reauthorizes the current role', () => {
  const { studio, document, changeRoles } = setup()
  try {
    const replacement = document.executeCommand({ id: 'doc.command.insert-text', text: 'cafe\u0301', activeContentControlId: 'buyer-field' }, range(5, 9))
    assert.equal(replacement.changed, true)
    assert.equal(value(document), 'cafe\u0301')
    const removal = document.executeCommand({ id: 'doc.command.delete', direction: -1, activeContentControlId: 'buyer-field' }, replacement.selection)
    assert.equal(removal.changed, true)
    assert.equal(value(document), 'caf')
    changeRoles(['seller', 'buyer'])
    const before = cloneModel(document.getModel()), revision = document.getModelRevision()
    assert.throws(() => document.undo(), /OFORM/i)
    assert.deepEqual(document.getModel(), before)
    assert.equal(document.getModelRevision(), revision)
    changeRoles(['buyer'])
    assert.equal(document.undo(), true)
    assert.equal(value(document), 'cafe\u0301')
    assert.equal(document.undo(), true)
    assert.equal(value(document), 'seed')
    assert.equal(document.redo(), true)
    assert.equal(value(document), 'cafe\u0301')
    assert.equal(document.getModel().blocks[0].runs.map(run => run.text).join(''), 'left cafe\u0301 and other')
  } finally { studio.dispose() }
})

test('role forgery, crossed selections and actors without a role leave content and history unchanged', () => {
  const { studio, document, changeRoles } = setup()
  try {
    const before = cloneModel(document.getModel()), revision = document.getModelRevision()
    assert.throws(() => document.executeContentControlCommand('doc.command.set-content-control-value', {
      controlId: 'seller-field', value: 'wrong', oformRoles: ['seller'],
    }), /OFORM/i)
    assert.throws(() => document.executeCommand({ id: 'doc.command.insert-text', text: 'x' }, range(4, 8)))
    assert.throws(() => document.executeCommand({ id: 'doc.command.insert-text', text: '\n' }, range(6)))
    for (const roles of [[], undefined]) {
      changeRoles(roles)
      assert.throws(() => document.executeCommand({ id: 'doc.command.insert-text', text: 'x', oformRoles: ['buyer'] }, range(6)), /OFORM/i)
    }
    assert.deepEqual(document.getModel(), before)
    assert.equal(document.getModelRevision(), revision)
    assert.equal(document.undo(), false)
  } finally { studio.dispose() }
})

test('an unresolved native field stays in place but cannot be filled even by a named actor', () => {
  const { studio, document } = setup({ unavailable: true })
  try {
    assert.throws(() => document.executeContentControlCommand('doc.command.set-content-control-value', { controlId: 'buyer-field', value: 'changed' }), /OFORM/i)
    assert.equal(value(document), 'seed')
    assert.equal(document.undo(), false)
  } finally { studio.dispose() }
})
