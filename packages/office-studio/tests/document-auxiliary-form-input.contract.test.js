import assert from 'node:assert/strict'
import { existsSync } from 'node:fs'
import { readFile } from 'node:fs/promises'
import { afterAll, beforeAll, test } from 'vitest'
import { createServer } from 'vite'

let server, OfficeStudio, FDocument, createBlankDocument, createParagraph, runText, insertDocumentNote,
  EMPTY_SECTION_HEADER_FOOTER, applyImportedDocumentRevisions, projectDocumentStoryBlocks, documentBlockHostForId,
  documentModelForBlockHost, contentControlText, canInputDocumentProtectedFormText, normalizeDocument, createWasmTaskControl

beforeAll(async () => {
  server = await createServer({ cacheDir: 'node_modules/.vite/document-auxiliary-form-input', optimizeDeps: { noDiscovery: true },
    server: { middlewareMode: true, hmr: false, ws: false }, appType: 'custom', logLevel: 'error' })
  const load = path => server.ssrLoadModule(`/packages/office-studio/src/${path}.ts`)
  ;({ OfficeStudio } = await load('api/office-studio'))
  ;({ FDocument } = await load('api/facade'))
  ;({ createBlankDocument } = await load('domain/model'))
  ;({ createParagraph, runText } = await load('features/document/model/document-model'))
  ;({ insertDocumentNote } = await load('features/document/notes/document-note-editing'))
  ;({ EMPTY_SECTION_HEADER_FOOTER } = await load('features/document/services/section-header-footer'))
  ;({ applyImportedDocumentRevisions } = await load('parser/document-native-revisions'))
  ;({ projectDocumentStoryBlocks } = await load('features/document/model/document-story-blocks'))
  ;({ documentBlockHostForId } = await load('features/document/model/document-block-host'))
  ;({ documentModelForBlockHost } = await load('features/document/services/document-block-host'))
  ;({ contentControlText } = await load('features/document/services/content-controls'))
  ;({ canInputDocumentProtectedFormText } = await load('features/document/services/document-protected-form-input'))
  ;({ normalizeDocument } = await load('parser/documentNormalizer'))
  ;({ createWasmTaskControl } = await load('platform/wasm/task-protocol'))
})
afterAll(async () => { await server?.close() })

const userId = 'form-editor'
const prefix = 'left ', suffix = ' right'
const points = (blockId, start, end = start) => ({ anchor: { blockId, offset: start }, focus: { blockId, offset: end } })
const paragraph = (id, text) => ({ ...createParagraph(text), id })
const story = block => projectDocumentStoryBlocks({ blocks: [block], runs: [], paragraphs: [] }, 'display').content

function fixture() {
  const model = createBlankDocument(); model.id = 'auxiliary-forms'
  model.blocks = [paragraph('body', 'Unaffected body')]; model.wordCount = 14
  model.sectionHeaderFooters = { first: { ...EMPTY_SECTION_HEADER_FOOTER, storyContent: {} } }
  model.contentControls = []
  function field(name, blockId, value, formKey = name, textForm) {
    model.contentControls.push({ id: `field-${name}`, tag: name, type: 'text', placement: 'inline', blockId, value,
      startOffset: prefix.length, endOffset: prefix.length + value.length, form: { key: formKey, required: true }, ...(textForm && { textForm }) })
  }
  for (const [name, value] of [['header', 'seed'], ['footer', '1234']]) {
    const text = prefix + value + suffix, block = paragraph(`${name}-paragraph`, text)
    model.sectionHeaderFooters.first[name] = text
    model.sectionHeaderFooters.first.storyContent[name] = story(block)
    field(name, block.id, value, name, name === 'footer' ? { format: { type: 'mask', value: '99-99' } } : undefined)
  }
  for (const [kind, offset] of [['footnote', 2], ['endnote', 9]]) {
    const inserted = insertDocumentNote(model, points('body', offset), kind, { noteId: `${kind}-form`,
      content: story(paragraph(`${kind}-paragraph`, prefix + 'seed' + suffix)) })
    field(kind, inserted.note.content.blocks[0].id, 'seed', 'shared-note-form')
  }
  applyImportedDocumentRevisions(model, { version: 1, tracking: false, revisions: [], protection: { edit: 'forms', enforcement: '1' } },
    () => assert.fail('No tracked runs in this form'))
  return model
}

function open(model) {
  const studio = new OfficeStudio({ document: model, currentUserId: userId })
  studio.activateDocument(model.id)
  return { studio, document: new FDocument(studio, model.id) }
}

function getField(model, tag) {
  const control = model.contentControls.find(item => item.tag === tag)
  assert.ok(control, `Missing ${tag} SDT`)
  const host = documentBlockHostForId(model, control.blockId)
  assert.ok(host, `Missing ${tag} story owner`)
  return { control, host, selection: points(control.blockId, control.startOffset, control.endOffset) }
}
function fill(document, tag, text) {
  const { control, host, selection } = getField(document.getModel(), tag)
  return document.executeCommand({ id: 'doc.command.insert-text', host, activeContentControlId: control.id, text }, selection)
}
function assertField(model, tag, value) {
  const { control, host } = getField(model, tag)
  if (tag === 'header' || tag === 'footer') {
    assert.equal(host.kind, 'story'); assert.equal(host.story, tag)
    assert.equal(model.sectionHeaderFooters[host.sectionId][tag], prefix + value + suffix)
  } else {
    assert.equal(host.kind, 'note'); assert.equal(host.noteKind, tag)
    const note = model[tag === 'footnote' ? 'footnotes' : 'endnotes'][host.noteId]
    assert.equal(note.text, prefix + value + suffix)
  }
  assert.equal(control.placement, 'inline')
  assert.equal(control.value, value)
  assert.equal(contentControlText(model, control), value)
  const block = documentModelForBlockHost(model, host).blocks.find(block => block.id === control.blockId)
  assert.equal(runText(block.runs), prefix + value + suffix)
}

test('protected auxiliary form typing resolves the current owner, preserves boundaries and replays a cross-note edit', () => {
  const { studio, document } = open(fixture())
  try {
    const model = document.getModel(), body = structuredClone(model.blocks), count = model.wordCount
    const { control, host, selection } = getField(model, 'footnote')
    const actor = { userId, documentId: document.id }
    assert.equal(canInputDocumentProtectedFormText(model, selection, actor, control.id, host), true)
    assert.equal(canInputDocumentProtectedFormText(model, selection, actor, control.id), false)
    const result = fill(document, 'footnote', 'cafe\u0301')
    assert.equal(result.changed, true); assert.deepEqual(result.host, host)
    assertField(document.getModel(), 'footnote', 'cafe\u0301'); assertField(document.getModel(), 'endnote', 'cafe\u0301')
    const deletion = document.executeCommand({ id: 'doc.command.delete', direction: -1, host, activeContentControlId: control.id }, result.selection)
    assert.equal(deletion.changed, true)
    assertField(document.getModel(), 'footnote', 'caf'); assertField(document.getModel(), 'endnote', 'caf')
    const left = points(control.blockId, control.startOffset), revision = document.getModelRevision()
    assert.equal(document.executeCommand({ id: 'doc.command.delete', direction: -1, host, activeContentControlId: control.id }, left).changed, false)
    assert.equal(document.getModelRevision(), revision)
    assert.equal(document.undo(), true)
    assertField(document.getModel(), 'footnote', 'cafe\u0301'); assertField(document.getModel(), 'endnote', 'cafe\u0301')
    assert.equal(document.undo(), true)
    assertField(document.getModel(), 'footnote', 'seed'); assertField(document.getModel(), 'endnote', 'seed')
    assert.equal(document.redo(), true)
    assertField(document.getModel(), 'footnote', 'cafe\u0301'); assertField(document.getModel(), 'endnote', 'cafe\u0301')
    assert.deepEqual(document.getModel().blocks, body)
    assert.equal(document.getModel().wordCount, count)
  } finally { studio.dispose() }
})

test('wrong, linked, decoration and permission-denied hosts cannot publish protected input', () => {
  const model = fixture()
  model.blocks.push({ ...paragraph('linked', ''), type: 'sectionBreak', sectionBreak: { type: 'nextPage' } }, paragraph('body-2', 'Next section'))
  model.sectionHeaderFooters.linked = { ...EMPTY_SECTION_HEADER_FOOTER, storyLinkToPrevious: { header: true } }
  const separator = paragraph('note-separator', prefix + 'seed' + suffix)
  model.noteSettings = { ...model.noteSettings, footnote: { ...model.noteSettings?.footnote, separator: story(separator) } }
  model.contentControls.push({ id: 'field-separator', tag: 'separator', type: 'text', placement: 'inline',
    blockId: separator.id, startOffset: prefix.length, endOffset: prefix.length + 4, value: 'seed' })
  getField(model, 'footer').control.metadata = { nativeOformRole: { unavailable: true, unsupportedOwner: true } }
  const endnote = getField(model, 'endnote')
  model.permissionRules = [{ id: 'deny-endnote', scope: 'entity', targetId: `endnote:${endnote.host.noteId}`,
    action: 'edit', effect: 'deny', userIds: [userId] }]
  const { studio, document } = open(model)
  try {
    const before = structuredClone(document.getModel()), revision = document.getModelRevision()
    const { control, host, selection } = getField(before, 'header')
    const cmd = { id: 'doc.command.insert-text', host, activeContentControlId: control.id, text: 'x' }
    assert.throws(() => document.executeCommand(cmd, points(control.blockId, control.startOffset - 1, control.endOffset)))
    assert.throws(() => document.executeCommand({ ...cmd, host: { ...host, story: 'footer' } }, selection))
    assert.throws(() => document.executeCommand({ ...cmd, host: { ...host, sectionId: 'linked' } }, selection))
    assert.throws(() => fill(document, 'separator', 'x'), /note separators/i)
    assert.throws(() => fill(document, 'footer', 'x'), /OFORM/i)
    assert.throws(() => fill(document, 'footnote', 'x'), /permission denied/i)
    assert.throws(() => fill(document, 'endnote', 'x'), /permission denied/i)
    assert.deepEqual(document.getModel(), before)
    assert.equal(document.getModelRevision(), revision)
    assert.equal(document.undo(), false)
  } finally { studio.dispose() }
})

const wasmFiles = ['wasm/office_parser', 'wasm-writer/office_writer'].map(path => ({
  js: new URL(`../../../public/${path}.js`, import.meta.url), wasm: new URL(`../../../public/${path}_bg.wasm`, import.meta.url),
}))

// Clean checkouts generate these artifacts with build:wasm and build:writer.
test.skipIf(!wasmFiles.every(({ js, wasm }) => existsSync(js) && existsSync(wasm)))('native DOCX reopens protected SDTs in all four auxiliary stories after a checked completion', async () => {
  const [parser, writer] = await Promise.all(wasmFiles.map(async ({ js, wasm }) => {
    const [mod, bytes] = await Promise.all([import(/* @vite-ignore */ js.href), readFile(wasm)])
    mod.initSync({ module: bytes }); return mod
  }))
  async function parseDocx(bytes, name, unitId) {
    assert.deepEqual(Array.from(bytes.subarray(0, 4)), [0x50, 0x4b, 0x03, 0x04])
    const parse = createWasmTaskControl('parse', `${name}-parse`, unitId, 0)
    const parsed = await parser.parse_document(bytes, `${name}.docx`, parse)
    assert.equal(parsed.context.requestId, parse.requestId)
    assert.equal(parsed.envelope.format, 'docx')
    return normalizeDocument(parsed.envelope)
  }
  async function saveDocx(model, name) {
    const write = createWasmTaskControl('export', `${name}-write`, model.id, 0)
    const result = await writer.write_office_utf8('document', new TextEncoder().encode(JSON.stringify(model)), write, { format: 'docx' })
    try {
      assert.equal(result.metadata().context.requestId, write.requestId)
      return result.copy_bytes()
    } finally { result.free() }
  }
  // Hand-authored OOXML: four ordinary inline SDTs, an incomplete footer mask,
  // two note references and native forms protection in settings.xml.
  const source = await readFile(new URL('./fixtures/document-auxiliary-forms.docx', import.meta.url))
  const imported = await parseDocx(source, 'auxiliary-source', 'auxiliary-forms')
  const { studio, document } = open(imported)
  try {
    assert.equal(document.getReviewState().nativeProtection.mode, 'forms')
    for (const [tag, value] of [['header', 'seed'], ['footer', '1234'], ['footnote', 'seed'], ['endnote', 'seed']]) {
      assertField(document.getModel(), tag, value)
      assert.match(getField(document.getModel(), tag).control.rawSdtPr, /<w:text\b/)
    }
    assert.equal(fill(document, 'header', '').changed, true)
    const before = structuredClone(document.getModel()), revision = document.getModelRevision()
    const blocked = document.completeForms()
    assert.equal(blocked.changed, false); assert.equal(blocked.valid, false)
    assert.ok(blocked.issues.some(issue => issue.controlId === getField(before, 'header').control.id && issue.code === 'required'))
    assert.deepEqual(document.getModel(), before); assert.equal(document.getModelRevision(), revision)
    assert.equal(fill(document, 'header', 'Report \u{1f4cb}').changed, true)
    assert.equal(fill(document, 'endnote', 'Shared \u03a9').changed, true)
    assert.equal(fill(document, 'footer', '5678').changed, true)
    assertField(document.getModel(), 'footer', '5678')
    const completed = document.completeForms()
    assert.equal(completed.valid, true); assert.equal(completed.changed, true)
    assertField(document.getModel(), 'footer', '56-78')
    assert.equal(document.undo(), true); assertField(document.getModel(), 'footer', '5678')
    assert.equal(document.redo(), true); assertField(document.getModel(), 'footer', '56-78')
    const saved = await saveDocx(document.getModel(), 'auxiliary-filled')
    const reopened = open(await parseDocx(saved, 'auxiliary-filled', document.id))
    try {
      assert.equal(reopened.document.getReviewState().nativeProtection.mode, 'forms')
      for (const [tag, value] of [['header', 'Report \u{1f4cb}'], ['footer', '56-78'], ['footnote', 'Shared \u03a9'], ['endnote', 'Shared \u03a9']]) {
        assertField(reopened.document.getModel(), tag, value)
        assert.match(getField(reopened.document.getModel(), tag).control.rawSdtPr, /<w:text\b/)
      }
      assert.equal(reopened.document.validateForms().valid, true)
      const blockId = reopened.document.getModel().blocks[0].id
      assert.throws(() => reopened.document.executeCommand({ id: 'doc.command.insert-text', text: 'unapproved' }, points(blockId, 0)))
      assert.equal(fill(reopened.document, 'header', 'Editable again').changed, true)
      assertField(reopened.document.getModel(), 'header', 'Editable again')
    } finally { reopened.studio.dispose() }
  } finally { studio.dispose() }
})
