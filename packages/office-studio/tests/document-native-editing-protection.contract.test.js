import assert from 'node:assert/strict'
import { afterAll, beforeAll, test } from 'vitest'
import { createServer } from 'vite'

// Native DOCX restriction contract. Execution is deferred with other Docs validation.
let server, OfficeStudio, FDocument, createBlankDocument, createParagraph, cloneModel, applyImportedDocumentRevisions
let prepareDocumentReviewProtectionCommit, assertDocumentReviewProtectionPublication, applyDocumentCommentEdit
beforeAll(async () => {
  server = await createServer({ cacheDir: 'node_modules/.vite/native-editing-protection', optimizeDeps: { noDiscovery: true },
    server: { middlewareMode: true, hmr: false, ws: false }, appType: 'custom', logLevel: 'error' })
  const load = path => server.ssrLoadModule(`/packages/office-studio/src/${path}.ts`)
  ;({ OfficeStudio } = await load('api/office-studio'))
  ;({ FDocument } = await load('api/facade'))
  ;({ createBlankDocument } = await load('domain/model'))
  ;({ cloneModel } = await load('domain/serialization'))
  ;({ createParagraph } = await load('features/document/model/document-model'))
  ;({ applyImportedDocumentRevisions } = await load('parser/document-native-revisions'))
  ;({ prepareDocumentReviewProtectionCommit, assertDocumentReviewProtectionPublication } = await load('features/document/model/document-review-protection'))
  ;({ applyDocumentCommentEdit } = await load('features/document/comments/document-comment-edit'))
})
afterAll(async () => { await server?.close() })

const text = model => model.blocks.map(block => block.runs.map(run => run.text).join(''))
const selection = (blockId = 'prose', from = 0, to = 4) => ({ anchor: { blockId, offset: from }, focus: { blockId, offset: to } })
const actor = { documentId: 'editing-protection', userId: 'author', displayName: 'Author' }
function fixture(edit, enforcement = '1') {
  const model = createBlankDocument(); model.id = actor.documentId
  model.blocks = [{ ...createParagraph('Protected prose'), id: 'prose' }, { ...createParagraph('Old'), id: 'answer' },
    { ...createParagraph('Locked'), id: 'locked-answer' }]
  model.contentControls = [
    { id: 'answer-field', type: 'text', blockId: 'answer', startOffset: 0, endOffset: 3, value: 'Old', form: { required: true } },
    { id: 'locked-field', type: 'text', blockId: 'locked-answer', startOffset: 0, endOffset: 6, value: 'Locked', lock: 'contentLocked' },
  ]
  if (edit) applyImportedDocumentRevisions(model, { version: 1, tracking: false, revisions: [], protection: { edit, enforcement } }, () => assert.fail('No tracked runs in this file'))
  return model
}
function open(model) {
  const studio = new OfficeStudio({ document: model, currentUserId: actor.userId }); studio.activateDocument(model.id)
  return { studio, document: new FDocument(studio, model.id) }
}
const fill = (document, value, controlId = 'answer-field') => document.executeContentControlCommand('doc.command.set-content-control-value', { controlId, value })
const comment = document => document.editThreadComment({ kind: 'create', selection: selection(), text: 'Anchor unchanged' })

for (const mode of ['readOnly', 'comments', 'forms']) test(`${mode} rejects arbitrary author content, settings and synchronized snapshots`, () => {
  const { studio, document } = open(fixture(mode))
  try {
    const before = cloneModel(document.getModel()), revision = document.getModelRevision(), generation = document.getHistoryGeneration()
    assert.throws(() => studio.commitDocument(document.id, 'Untrusted draft', draft => { draft.blocks[0].runs[0].text = 'Injected' }))
    assert.throws(() => studio.commitDocument(document.id, 'Untrusted settings', draft => { delete draft.metadata.documentReviewProtection }))
    assert.throws(() => document.setLocalRevisionTracking(true))
    const snapshot = studio.getSynchronizedContent(document.id)
    snapshot.blocks[0].runs[0].text = 'Injected by sync'
    assert.throws(() => studio.applySynchronizedContent(snapshot, { modelRevision: revision, historyGeneration: generation }))
    assert.equal(document.getModelRevision(), revision)
    assert.deepEqual(document.getModel(), before)
    assert.equal(document.undo(), false)
  } finally { studio.dispose() }
})

test('comment-only admits real thread work despite host edit denial; never turns it into text or form permission', () => {
  const model = fixture('comments')
  model.permissionRules = [{ id: 'no-document-edit', scope: 'document', action: 'edit', effect: 'deny', userIds: [actor.userId] }]
  const { studio, document } = open(model)
  try {
    const result = comment(document), id = result.commentId
    assert.ok(id); assert.equal(result.changed, true)
    assert.equal(document.editThreadComment({ kind: 'reply', commentId: id, text: 'Follow-up' }).changed, true)
    assert.equal(document.editThreadComment({ kind: 'resolve', commentId: id, resolved: true }).changed, true)
    assert.equal(document.getModel().comments[id].resolved, true)
    assert.equal(document.undo(), true)
    assert.equal(document.getModel().comments[id].resolved, false)
    assert.equal(document.redo(), true)
    assert.equal(document.getModel().comments[id].messages.length, 2)
    assert.deepEqual(text(document.getModel()), text(model))
    assert.throws(() => fill(document, 'No'))
  } finally { studio.dispose() }
})

test('commenting in a header writes only the thread, and a hidden anchor cannot be commented on', () => {
  const model = fixture('comments'), header = { ...createParagraph('Header text'), id: 'header-paragraph' }
  const host = { kind: 'story', sectionId: 'first', story: 'header' }
  model.sectionHeaderFooters = { first: { header: 'Header text', footer: '', firstPageHeader: '', firstPageFooter: '', evenPageHeader: '',
    evenPageFooter: '', differentFirstPage: false, differentOddEven: false, linkToPrevious: false,
    storyContent: { header: { blocks: [header], runs: header.runs, paragraphs: [{ startOffset: 0, endOffset: 11, style: header.style }] } } } }
  const { studio, document } = open(model)
  const edit = { kind: 'create', host, selection: selection(header.id), text: 'At header' }
  try {
    const source = cloneModel(document.getModel().sectionHeaderFooters)
    const result = document.editThreadComment(edit)
    assert.equal(document.getModel().comments[result.commentId].anchor[0].blockId, header.id)
    assert.deepEqual(document.getModel().sectionHeaderFooters, source)
  } finally { studio.dispose() }
  const restricted = cloneModel(model)
  restricted.permissionRules = [{ id: 'private-header', scope: 'paragraph', targetId: header.id, action: 'view', effect: 'deny', userIds: [actor.userId] }]
  assert.throws(() => applyDocumentCommentEdit(restricted, edit, actor), /permission denied/)
})

test('comment grants are bound to the checked author and cannot carry mixed body or hidden metadata', () => {
  const model = fixture('comments'), mixed = cloneModel(model)
  applyDocumentCommentEdit(mixed, { kind: 'create', selection: selection(), text: 'New thread' }, actor)
  mixed.metadata.hiddenWrite = { changed: true }
  assert.throws(() => prepareDocumentReviewProtectionCommit(model, mixed), /仅允许评论/)
  const candidate = cloneModel(model)
  applyDocumentCommentEdit(candidate, { kind: 'create', selection: selection(), text: 'New thread' }, actor)
  const publication = prepareDocumentReviewProtectionCommit(model, candidate)
  assert.throws(() => assertDocumentReviewProtectionPublication(model, cloneModel(candidate)), /仅允许评论/)
  assert.throws(() => assertDocumentReviewProtectionPublication(model, cloneModel(candidate), publication, { ...actor, userId: 'different' }), /仅允许评论/)
  assert.doesNotThrow(() => assertDocumentReviewProtectionPublication(model, cloneModel(candidate), publication, actor))
})

test('form-only publishes a checked field value and exact undo/redo; locked field, comments, definitions and raw XML cannot write', () => {
  const { studio, document } = open(fixture('forms'))
  try {
    const source = cloneModel(document.getModel())
    assert.throws(() => comment(document))
    assert.throws(() => fill(document, 'Not allowed', 'locked-field'), /locked/i)
    assert.throws(() => document.executeContentControlCommand('doc.command.update-content-control', { controlId: 'answer-field', patch: { alias: 'Redefined' } }))
    assert.throws(() => document.setCustomXmlParts([{ partName: 'customXml/item.xml', xml: '<root/>' }]))
    assert.deepEqual(document.getModel(), source)
    assert.equal(fill(document, '新🙂'), true)
    assert.deepEqual(text(document.getModel()), ['Protected prose', '新🙂', 'Locked'])
    assert.equal(document.getModel().contentControls[0].value, '新🙂')
    assert.equal(document.undo(), true)
    assert.deepEqual(text(document.getModel()), text(source))
    assert.equal(document.redo(), true)
    assert.deepEqual(text(document.getModel()), ['Protected prose', '新🙂', 'Locked'])
  } finally { studio.dispose() }
})

test('read-only denies both channels and passwordless protection changes preserve a history boundary', async () => {
  const { studio, document } = open(fixture())
  try {
    assert.equal(fill(document, 'Before lock'), true)
    assert.equal(await document.setDocumentProtection('readOnly'), true)
    assert.equal(document.undo(), false)
    assert.throws(() => comment(document), /只读/)
    assert.throws(() => fill(document, 'No write'), /只读/)
    assert.equal(await document.setDocumentProtection(null), true)
    assert.deepEqual(document.getReviewState().nativeProtection, { mode: 'readOnly', enforced: false, reviewOnly: false, passwordRequired: false })
    assert.equal(fill(document, 'After lock'), true)
  } finally { studio.dispose() }
})

test('forms-only does not let an ordinary picture asset fulfill or overwrite an imported signature field', () => {
  const model = fixture('forms'), fieldId = 'signing-field'
  const asset = { src: 'https://example.test/ink.png', width: 48, height: 24, alt: 'Existing artwork' }
  model.blocks.push({ ...createParagraph(''), id: 'signing-anchor' },
    { ...createParagraph(''), id: 'signing-artwork', type: 'image', runs: [], metadata: { image: asset } })
  model.contentControls.push({ id: fieldId, type: 'picture', placement: 'block', blockId: 'signing-anchor', startOffset: 0, endOffset: 0,
    form: { required: true }, blockRange: { blockIds: ['signing-anchor', 'signing-artwork'] },
    metadata: { pictureBlockId: 'signing-artwork', nativeSignatureForm: true } })
  const { studio, document } = open(model)
  try {
    const before = cloneModel(document.getModel()), revision = document.getModelRevision()
    const validation = document.validateForms()
    assert.equal(validation.values.find(item => item.controlId === fieldId).filled, false)
    assert.match(validation.issues.find(item => item.controlId === fieldId).message, /\u7b7e\u7f72/)
    assert.throws(() => document.executeContentControlCommand('doc.command.replace-picture-content-control-image', {
      controlId: fieldId, image: { ...asset, src: 'https://example.test/replacement.png' },
    }), /\u7b7e\u540d/)
    assert.equal(document.getModelRevision(), revision)
    assert.deepEqual(document.getModel(), before)
    assert.equal(document.undo(), false)
    assert.equal(fill(document, 'Unrelated permitted value'), true)
  } finally { studio.dispose() }
})
