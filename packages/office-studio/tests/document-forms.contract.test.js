import assert from 'node:assert/strict'
import { afterAll, beforeAll, test } from 'vitest'
import { createServer } from 'vite'

// DOC-11 implementation drafts; execution awaits the unified validation phase.
let server, api, modelUtils, controls, formats, forms, bindings, properties
beforeAll(async () => {
  server = await createServer({ cacheDir: 'node_modules/.vite/document-forms', optimizeDeps: { noDiscovery: true },
    server: { middlewareMode: true, hmr: false, ws: false }, appType: 'custom', logLevel: 'error' })
  api = await server.ssrLoadModule('/packages/office-studio/src/index.ts')
  modelUtils = await server.ssrLoadModule('/packages/office-studio/src/features/document/model/document-model.ts')
  const service = name => server.ssrLoadModule(`/packages/office-studio/src/features/document/services/${name}.ts`)
  controls = await service('content-controls'); formats = await service('document-text-form-format')
  forms = await service('document-form-validation'); bindings = await service('content-control-bindings')
  properties = await service('content-control-properties')
})
afterAll(async () => { await server?.close() })
function fixture(value = '12', patch = {}) {
  const model = api.createBlankDocument(); model.id = 'forms'; model.contentControls = []
  model.blocks = [modelUtils.createParagraph(value)]; model.blocks[0].id = 'source'
  controls.createDocumentContentControl(model, { id: 'source', type: 'text', blockId: 'source', startOffset: 0,
    endOffset: value.length, form: { key: 'number', required: true }, textForm: { maxCharacters: 3, format: { type: 'digit' } }, ...patch })
  return model
}
function peer(model, id = 'peer', patch = {}) {
  const block = modelUtils.createParagraph('12'); block.id = id; model.blocks.push(block)
  controls.createDocumentContentControl(model, { id, type: 'text', blockId: id, startOffset: 0, endOffset: 2,
    form: { key: 'number' }, textForm: { maxCharacters: 3 }, ...patch })
}
function open(model) {
  const studio = new api.OfficeStudio({ document: model, currentUserId: 'editor' }); studio.activateDocument(model.id)
  return { studio, document: new api.FDocument(studio, model.id) }
}
const text = (model, id) => controls.contentControlText(model, model.contentControls.find(control => control.id === id))

test('format vocabulary handles Unicode letters, scalar limits and ASCII-only digits', () => {
  assert.equal(formats.documentTextFormFormatAccepts({ type: 'letter' }, '中文é𐐀', false), true)
  assert.equal(formats.documentTextFormFormatAccepts({ type: 'letter' }, 'e\u0301', false), false)
  assert.equal(formats.documentTextFormFormatAccepts({ type: 'digit' }, '１２', false), false)
  assert.doesNotThrow(() => formats.assertDocumentTextFormInput({ maxCharacters: 1 }, '😀'))
  assert.throws(() => formats.assertDocumentTextFormInput({ maxCharacters: 1 }, '😀a'))
  assert.throws(() => formats.assertDocumentTextFormInput({ format: { type: 'none', symbols: 'a😀' } }, 'b'))
})
test('mask completion checks exact token positions, escapes and mask-owned maximum', () => {
  const format = { type: 'mask', value: '99-OO\\X' }
  assert.equal(formats.documentTextFormFormatAccepts(format, '12-中7X', true), true)
  assert.equal(formats.documentTextFormFormatAccepts(format, '12-中7', true), false)
  assert.equal(formats.documentTextFormFormatAccepts(format, 'a', false), true)
  assert.equal(formats.documentTextFormMaximumCharacters({ maxCharacters: 99, format }), 6)
  assert.equal(formats.formatDocumentTextFormMask('1234', '99-99'), '12-34')
  assert.equal(formats.documentTextFormMask('X\\').length, 1)
})
test('regexp follows explicit anchors and optional text stays subject to complete validation', () => {
  assert.equal(formats.documentTextFormFormatAccepts({ type: 'regExp', value: '[0-9]+' }, 'a12b', true), true)
  assert.equal(formats.documentTextFormFormatAccepts({ type: 'regExp', value: '^[0-9]+$' }, 'a12b', true), false)
  assert.equal(formats.documentTextFormFormatAccepts({ type: 'regExp', value: '^12$' }, '1', false), true)
  const model = fixture('1', { form: { required: false }, textForm: { format: { type: 'regExp', value: '^12$' } } })
  assert.deepEqual(forms.validateDocumentForms(model).issues.map(issue => issue.code), ['format'])
  assert.equal(forms.validateDocumentForms(model).allRequiredFilled, false)
})
test('placeholder text never fills a required form or trips its character restrictions', () => {
  const model = fixture('12', { placeholder: 'Enter a number' }); controls.resetDocumentContentControlPlaceholder(model, 'source')
  const result = forms.validateDocumentForms(model)
  assert.equal(result.values[0].value, ''); assert.equal(result.values[0].filled, false)
  assert.deepEqual(result.issues.map(issue => issue.code), ['required'])
})
test('property validation rejects malformed format rules and non-text format ownership', () => {
  for (const textForm of [{ maxCharacters: 1.5 }, { format: { type: 'regExp', value: '[' } }, { format: { type: 'mask' } }]) {
    assert.throws(() => properties.validateContentControlPropertyPatch({ type: 'text', textForm }))
  }
  assert.throws(() => properties.validateContentControlPropertyPatch({ type: 'checkbox', textForm: {} }))
  assert.throws(() => properties.validateContentControlPropertyPatch({ form: { required: 'true' } }))
})
test('explicit invalid input leaves the model unchanged', () => {
  const model = fixture(), snapshot = structuredClone(model)
  for (const value of ['1234', 'abc']) {
    assert.throws(() => controls.setDocumentContentControlValue(model, 'source', value))
    assert.deepEqual(model, snapshot)
  }
})
test('ordinary typing uses the same text-form guard and leaves history unchanged on rejection', () => {
  const { studio, document } = open(fixture())
  try {
    const selection = { anchor: { blockId: 'source', offset: 2 }, focus: { blockId: 'source', offset: 2 } }
    const before = JSON.stringify(document.getModel())
    assert.throws(() => studio.executeCommandSync('doc.command.insert-text', { unitId: 'forms', selection,
      command: { id: 'doc.command.insert-text', text: 'x', activeContentControlId: 'source' } }), /字符格式/)
    assert.equal(JSON.stringify(document.getModel()), before)
  } finally { studio.dispose() }
})
test('same-key forms synchronize by type inside one undo transaction', () => {
  const model = fixture(); peer(model); peer(model, 'other-type', { type: 'richText', textForm: undefined })
  const { studio, document } = open(model)
  try {
    document.getContentControl('source').setValue('123')
    assert.equal(text(document.getModel(), 'peer'), '123'); assert.equal(text(document.getModel(), 'other-type'), '12')
    assert.equal(document.validateForms().valid, true)
    document.undo(); assert.equal(text(document.getModel(), 'source'), '12'); assert.equal(text(document.getModel(), 'peer'), '12')
    document.redo(); assert.equal(text(document.getModel(), 'peer'), '123')
  } finally { studio.dispose() }
})
test('a locked or invalid peer rolls back the originating form transaction', () => {
  for (const patch of [{ lock: 'contentLocked' }, { textForm: { maxCharacters: 2 } }]) {
    const model = fixture(); peer(model, 'peer', patch); const { studio, document } = open(model)
    try {
      const before = JSON.stringify(document.getModel())
      assert.throws(() => document.getContentControl('source').setValue('123'))
      assert.equal(JSON.stringify(document.getModel()), before)
    } finally { studio.dispose() }
  }
})
test('conflicting same-key edits are rejected without publishing a partial synchronization', () => {
  const before = fixture(); peer(before); const draft = structuredClone(before)
  controls.setDocumentContentControlValue(draft, 'source', '1'); controls.setDocumentContentControlValue(draft, 'peer', '2')
  const staged = structuredClone(draft)
  assert.throws(() => bindings.synchronizeDocumentContentControlBindings(before, draft), /冲突/)
  assert.deepEqual(draft, staged)
})

test('public snapshot save and reopen retains form configuration and live validation', () => {
  const model = fixture(), { studio, document } = open(model); let reopened
  try {
    const snapshot = JSON.parse(JSON.stringify(document.save()))
    reopened = new api.OfficeStudio({ document: snapshot })
    const current = new api.FDocument(reopened, model.id)
    assert.deepEqual(current.getContentControl('source').getInfo().form, model.contentControls[0].form)
    assert.deepEqual(current.getContentControl('source').getInfo().textForm, model.contentControls[0].textForm)
    assert.equal(current.validateForms().valid, true)
  } finally { reopened?.dispose(); studio.dispose() }
})

function radios(checked = true, peerPatch = {}) {
  const model = fixture('x', { type: 'checkbox', textForm: undefined, form: { required: true, key: 'one' }, checkbox: { checked, groupKey: 'choices' } })
  peer(model, 'peer', { type: 'checkbox', textForm: undefined, form: { required: true, key: 'two' }, checkbox: { checked: false, groupKey: 'choices' }, ...peerPatch })
  return model
}
test('radio group selection updates native glyphs, satisfies group required state and undoes both values', () => {
  const { studio, document } = open(radios())
  try {
    assert.equal(document.validateForms().valid, true)
    document.getContentControl('peer').setChecked(true)
    const model = document.getModel()
    assert.equal(model.contentControls.find(control => control.id === 'source').checked, false)
    assert.equal(model.contentControls.find(control => control.id === 'peer').checked, true)
    assert.equal(text(model, 'source'), '○'); assert.equal(text(model, 'peer'), '●')
    assert.equal(document.validateForms().valid, true)
    document.undo()
    assert.equal(document.getContentControl('source').getInfo().checked, true)
    assert.equal(document.getContentControl('peer').getInfo().checked, false)
  } finally { studio.dispose() }
})
test('required radio groups report no selection and imported conflicting selections', () => {
  const empty = forms.validateDocumentForms(radios(false))
  assert.equal(empty.valid, false); assert.equal(empty.issues.every(issue => issue.code === 'required'), true)
  const model = radios(); model.contentControls.find(control => control.id === 'peer').checked = true
  assert.equal(forms.validateDocumentForms(model).issues.some(issue => issue.code === 'radio'), true)
})
test('a locked selected radio prevents another radio from being selected atomically', () => {
  const model = radios(); model.contentControls[0].lock = 'contentLocked'
  const { studio, document } = open(model)
  try {
    const before = JSON.stringify(document.getModel())
    assert.throws(() => document.getContentControl('peer').setChecked(true), /locked/)
    assert.equal(JSON.stringify(document.getModel()), before)
  } finally { studio.dispose() }
})
test('changing the selected radio group resolves peers in the new group through the property command', () => {
  const model = radios(true, { checkbox: { checked: true, groupKey: 'other' } })
  const { studio, document } = open(model)
  try {
    studio.executeCommandSync('doc.command.update-content-control', { unitId: model.id, controlId: 'source',
      patch: { checkbox: { checked: true, groupKey: 'other' } } })
    assert.equal(document.getContentControl('peer').getInfo().checked, false)
    document.undo(); assert.equal(document.getContentControl('peer').getInfo().checked, true)
  } finally { studio.dispose() }
})

test('form completion inserts mask literals, synchronizes peers and records one reversible edit', () => {
  const textForm = { format: { type: 'mask', value: '99-99' } }, model = fixture('1234', { textForm })
  peer(model, 'peer', { textForm })
  const { studio, document } = open(model)
  try {
    assert.equal(document.validateForms().valid, false)
    const completed = document.completeForms()
    assert.equal(completed.changed, true); assert.equal(completed.valid, true)
    assert.equal(text(document.getModel(), 'source'), '12-34'); assert.equal(text(document.getModel(), 'peer'), '12-34')
    const count = studio.editor.history.units[model.id].undo.length
    assert.equal(document.completeForms().changed, false)
    assert.equal(studio.editor.history.units[model.id].undo.length, count)
    document.undo(); assert.equal(text(document.getModel(), 'source'), '1234'); assert.equal(text(document.getModel(), 'peer'), '12')
  } finally { studio.dispose() }
})
test('completion never truncates authored characters and reports the untouched invalid value', () => {
  assert.equal(formats.formatDocumentTextFormMask('12345', '99-99'), '12345')
  const { studio, document } = open(fixture('12345', { textForm: { format: { type: 'mask', value: '99-99' } } }))
  try {
    const result = document.completeForms()
    assert.equal(result.changed, false); assert.equal(result.valid, false)
    assert.equal(result.values[0].value, '12345'); assert.equal(text(document.getModel(), 'source'), '12345')
  } finally { studio.dispose() }
})
test('completion cannot change a locked peer or expose a form denied view permission', () => {
  const model = fixture('1234', { textForm: { format: { type: 'mask', value: '99-99' } } })
  peer(model, 'peer', { lock: 'contentLocked' })
  const { studio, document } = open(model)
  try {
    const before = JSON.stringify(document.getModel())
    assert.throws(() => document.completeForms(), /locked/)
    assert.equal(JSON.stringify(document.getModel()), before)
  } finally { studio.dispose() }
  const protectedModel = fixture()
  protectedModel.permissionRules = [{ id: 'deny-view', scope: 'paragraph', targetId: 'source', action: 'view', effect: 'deny', userIds: ['editor'] }]
  const protectedDocument = open(protectedModel)
  try { assert.throws(() => protectedDocument.document.validateForms(), /permission denied/) }
  finally { protectedDocument.studio.dispose() }
})
