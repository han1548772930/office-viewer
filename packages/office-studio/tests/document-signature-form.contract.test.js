import assert from 'node:assert/strict'
import { afterAll, beforeAll, test } from 'vitest'
import { createServer } from 'vite'

// Deferred drafts. Native w:signature is separately covered by the production
// Rust writer/parser roundtrip; this does not claim certificate verification.
let server, OfficeStudio, FDocument, createBlankDocument, createParagraph, createControlInput, roleState, validateArtwork, cloneModel
beforeAll(async () => {
  server = await createServer({ cacheDir: 'node_modules/.vite/signature-forms', optimizeDeps: { noDiscovery: true },
    server: { middlewareMode: true, hmr: false, ws: false }, appType: 'custom', logLevel: 'error' })
  const load = path => server.ssrLoadModule(`/packages/office-studio/src/${path}.ts`)
  ;({ OfficeStudio } = await load('api/office-studio')); ({ FDocument } = await load('api/facade'))
  ;({ createBlankDocument } = await load('domain/model')); ({ createParagraph } = await load('features/document/model/document-model'))
  ;({ cloneModel } = await load('domain/serialization'))
  ;({ documentContentControlInputForSelection: createControlInput } = await load('features/document/controllers/content-control-insertion'))
  ;({ contentControlSignatureCommandState: roleState } = await load('features/document/commands/content-control-command-state'))
  ;({ validateDocumentSignatureArtwork: validateArtwork } = await load('features/document/services/document-signature-artwork'))
})
afterAll(async () => { await server?.close() })
const image = { src: 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aXuoAAAAASUVORK5CYII=',
  width: 150, height: 45, alt: '签名', mimeType: 'image/png' }
function setup(protectedForm = false, role, permissionRules) {
  const model = createBlankDocument(); model.id = 'signature-form'; model.blocks = [{ ...createParagraph('Sign here'), id: 'p' }]
  model.contentControls = [{ id: 'signature', type: 'picture', blockId: 'p', placement: 'inline', startOffset: 0, endOffset: 9,
    placeholder: 'Sign here', showingPlaceholder: true, form: { key: 'Approver', required: true },
    metadata: { nativeSignatureForm: true, ...(role ? { nativeOformRole: { role } } : {}) } }]
  if (protectedForm) model.metadata.documentReviewProtection = { edit: 'forms', enforcement: '1' }
  if (permissionRules) model.permissionRules = permissionRules
  let roles = role ? [role] : undefined
  const studio = new OfficeStudio({ document: model, currentUserId: 'actor', resolveDocumentFormRoles: () => roles })
  studio.activateDocument(model.id)
  return { studio, document: new FDocument(studio, model.id), changeRoles: next => { roles = next } }
}
const fill = (document, value = image) => document.executeContentControlCommand('doc.command.set-signature-form-image', { controlId: 'signature', image: value })
const clear = document => document.executeContentControlCommand('doc.command.clear-signature-form', { controlId: 'signature' })

test('signature insertion authors a picture form with a native marker and independent role key', () => {
  const model = createBlankDocument(); model.blocks = [{ ...createParagraph(''), id: 'p' }]
  const range = { anchor: { blockId: 'p', offset: 0 }, focus: { blockId: 'p', offset: 0 } }
  const input = createControlInput(model, 'signature', range, 'signature')
  assert.equal(input.type, 'picture'); assert.equal(input.metadata.nativeSignatureForm, true)
  assert.equal(input.form.key, 'signature'); assert.equal(input.showingPlaceholder, true)
})

test('signature value, clear, undo, redo and public reopening preserve the real picture field', () => {
  for (const protectedForm of [false, true]) {
    const { studio, document } = setup(protectedForm); let reopened
    try {
      assert.equal(document.validateForms().values[0].filled, false)
      assert.equal(fill(document), true)
      const info = document.getContentControl('signature').getInfo(), signed = cloneModel(document.getModel())
      assert.equal(info.metadata.nativeSignatureForm, true); assert.equal(info.showingPlaceholder, false)
      assert.equal(document.validateForms().valid, true)
      assert.equal(clear(document), true); assert.equal(document.validateForms().values[0].filled, false)
      assert.equal(document.getContentControl('signature').getInfo().metadata.pictureBlockId, undefined)
      assert.equal(document.undo(), true)
      assert.deepEqual(document.getModel().blocks, signed.blocks)
      assert.equal(document.validateForms().valid, true)
      assert.equal(document.redo(), true); assert.equal(document.validateForms().valid, false)
      assert.equal(document.undo(), true)
      reopened = new OfficeStudio({ document: JSON.parse(JSON.stringify(document.save())) })
      const saved = new FDocument(reopened, document.id)
      assert.equal(saved.getContentControl('signature').getInfo().metadata.nativeSignatureForm, true)
      assert.equal(saved.validateForms().values[0].filled, true)
    } finally { reopened?.dispose(); studio.dispose() }
  }
})

test('signature role checks apply before changing artwork and are rechecked for protected history', () => {
  const { studio, document, changeRoles } = setup(true, 'approver')
  try {
    assert.equal(roleState(document.getModel(), 'signature', { permission: { documentId: document.id, userId: 'actor', oformRoles: ['approver'] } }).available, true)
    fill(document)
    const before = cloneModel(document.getModel()), revision = document.getModelRevision()
    changeRoles(['observer'])
    assert.throws(() => clear(document), /OFORM/); assert.throws(() => fill(document), /OFORM/); assert.throws(() => document.undo(), /OFORM/)
    assert.deepEqual(document.getModel(), before); assert.equal(document.getModelRevision(), revision)
    changeRoles(['approver']); assert.equal(document.undo(), true)
  } finally { studio.dispose() }
})

test('ordinary image replacement and malformed or unrelated asset ownership cannot complete a signature', () => {
  const { studio, document } = setup()
  try {
    const before = cloneModel(document.getModel())
    assert.throws(() => document.getContentControl('signature').replacePicture(image), /签名/)
    assert.throws(() => fill(document, { ...image, width: NaN }), /宽度/)
    assert.deepEqual(document.getModel(), before); assert.equal(document.undo(), false)
  } finally { studio.dispose() }
})

test('signature artwork rejects empty input, non-finite points and unbounded strokes', () => {
  assert.throws(() => validateArtwork({ kind: 'type', text: '', font: 'Arial', color: '#000000' }))
  assert.throws(() => validateArtwork({ kind: 'draw', strokes: [{ width: 2, color: '#000000', points: [{ x: NaN, y: 0 }] }] }))
  assert.throws(() => validateArtwork({ kind: 'draw', strokes: [{ width: 2, color: '#000000', points: Array.from({ length: 16385 }, () => ({ x: 0, y: 0 })) }] }))
  assert.doesNotThrow(() => validateArtwork({ kind: 'type', text: '张三 😀', font: 'Arial', color: '#123456', italic: true }))
})

test('signature API and workbench reject hidden fields even when editing is allowed', () => {
  for (const protectedForm of [false, true]) {
    const { studio, document } = setup(protectedForm, undefined, [{ id: 'hidden', scope: 'paragraph', targetId: 'p',
      action: 'view', effect: 'deny', userIds: ['actor'] }])
    try {
      const before = cloneModel(document.getModel()), revision = document.getModelRevision()
      assert.equal(roleState(document.getModel(), 'signature', { permission: { documentId: document.id, userId: 'actor' } }).available, false)
      assert.throws(() => fill(document), /view permission denied/)
      assert.throws(() => clear(document), /view permission denied/)
      assert.deepEqual(document.getModel(), before); assert.equal(document.getModelRevision(), revision)
      assert.equal(document.undo(), false)
    } finally { studio.dispose() }
  }
})
