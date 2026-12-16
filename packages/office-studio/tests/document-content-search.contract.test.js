import assert from 'node:assert/strict'
import { afterAll, afterEach, beforeAll, test } from 'vitest'
import { createServer } from 'vite'

// DOC-08/09 continuation drafts. Runtime acceptance is deferred.
let server, domain, model, search, hosts, fields, controls, commands, publicBody, segments, OfficeStudio, FDocument, navigation
const studios = new Set()
beforeAll(async () => {
  server = await createServer({ server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' })
  domain = await server.ssrLoadModule('/packages/office-studio/src/domain/model.ts')
  model = await server.ssrLoadModule('/packages/office-studio/src/features/document/model/document-model.ts')
  search = await server.ssrLoadModule('/packages/office-studio/src/features/document/services/document-content-search.ts')
  hosts = await server.ssrLoadModule('/packages/office-studio/src/features/document/services/document-block-host.ts')
  fields = await server.ssrLoadModule('/packages/office-studio/src/features/document/model/document-text-fields.ts')
  controls = await server.ssrLoadModule('/packages/office-studio/src/features/document/services/content-controls.ts')
  commands = await server.ssrLoadModule('/packages/office-studio/src/api/document-search-commands.ts')
  publicBody = await server.ssrLoadModule('/packages/office-studio/src/api/document-public-body.ts')
  segments = await server.ssrLoadModule('/packages/office-studio/src/api/document-segments.ts')
  navigation = await server.ssrLoadModule('/packages/office-studio/src/features/document/controllers/document-search-navigation.ts')
  ;({ OfficeStudio } = await server.ssrLoadModule('/packages/office-studio/src/api/office-studio.ts'))
  ;({ FDocument } = await server.ssrLoadModule('/packages/office-studio/src/api/facade.ts'))
})
afterEach(() => { for (const studio of studios) studio.dispose(); studios.clear() })
afterAll(() => server?.close())
const copy = value => structuredClone(value)
const permission = { documentId: 'content-search', userId: 'editor' }
const paragraph = (id, text = 'alpha') => ({ ...model.createParagraph(text), id })
const point = (id, offset = 0) => ({ blockId: id, offset })
const selection = (id, start = 0, end = start) => ({ anchor: point(id, start), focus: point(id, end) })
const emptySection = () => ({ header: '', footer: '', firstPageHeader: '', firstPageFooter: '', evenPageHeader: '', evenPageFooter: '',
  differentFirstPage: false, differentOddEven: false, linkToPrevious: false })
function content(id, text = 'alpha') {
  const block = paragraph(id, text)
  return { blocks: [block], runs: copy(block.runs), paragraphs: [{ startOffset: 0, endOffset: text.length, style: copy(block.style) }] }
}
function fixture() {
  const value = { ...domain.createBlankDocument(), id: permission.documentId, name: 'Content search', blocks: [paragraph('body')] }
  const table = paragraph('table', ''); table.type = 'table'; table.runs = []
  const cell = paragraph('cell')
  table.metadata.table = { rows: [{ id: 'row', cells: [{ id: 'cell-owner', blocks: [cell], rowSpan: 1, colSpan: 1, style: {} }] }] }
  value.blocks.push(table)
  value.sectionHeaderFooters = { first: { ...emptySection(), header: 'alpha', footer: 'alpha',
    storyContent: { header: content('header'), footer: content('footer') } } }
  for (const [kind, id] of [['footnote', 'foot'], ['endnote', 'end']]) {
    const reference = paragraph(kind + '-reference', '1')
    reference.runs[0].metadata = { note: { type: kind, noteId: id } }
    value.blocks.push(reference)
    value[kind === 'footnote' ? 'footnotes' : 'endnotes'] = { [id]: { id, text: 'alpha', referenceBlockId: reference.id,
      referenceRunId: reference.runs[0].id, content: content(kind + '-content') } }
  }
  const dormant = content('dormant')
  dormant.metadata = { univerNoteDecorationSource: { version: 1, kind: 'footnote', type: 'continuationNotice', noteId: 'special-note' } }
  value.noteSettings = { footnote: { separator: content('separator'), metadata: { officeDormantNoteDecorations: { version: 1, contents: [dormant] } } } }
  return value
}
function open(value = fixture()) {
  const studio = new OfficeStudio({ document: value, currentUserId: permission.userId })
  studios.add(studio); studio.activateDocument(value.id)
  return { studio, document: new FDocument(studio, value.id) }
}
const findAll = value => search.findDocumentContentMatches(value, 'alpha', { scope: 'all', permissionContext: permission })
const hostText = (value, host) => fields.documentTextFieldParagraphs(host ? hosts.documentModelForBlockHost(value, host) : value).map(item => item.text).join('\n')

test('cooperative content search matches the synchronous all-story query and supports progress', async () => {
  const value = fixture(), progress = []
  const result = await search.findDocumentContentMatchesAsync(value, 'alpha', { scope: 'all', permissionContext: permission,
    execution: 'cooperative', onProgress: value => progress.push(value) })
  assert.deepEqual(result, findAll(value)); assert.equal(progress.at(-1).processedTargets, progress.at(-1).totalTargets)
})

test('cancel, stale owner and elapsed deadline discard every unpublished content search result', async () => {
  const value = fixture(), aborted = new AbortController(); aborted.abort()
  await assert.rejects(search.findDocumentContentMatchesAsync(value, 'alpha', { signal: aborted.signal, execution: 'cooperative' }), error => error.name === 'AbortError')
  await assert.rejects(search.findDocumentContentMatchesAsync(value, 'alpha', { deadline: Date.now() - 1, execution: 'cooperative' }), /截止/)
  let current = true
  await assert.rejects(search.findDocumentContentMatchesAsync(value, 'alpha', { execution: 'cooperative', scope: 'all',
    onProgress: () => { current = false }, assertCurrent: () => { if (!current) throw new DOMException('stale search owner', 'AbortError') } }), /stale search owner/)
})

test('all scope includes nested table text, notes and active/dormant separators while linked stories have one owner', () => {
  const value = fixture(), section = paragraph('second', ''); section.type = 'sectionBreak'; section.runs = []
  value.blocks.push(section); value.sectionHeaderFooters.second = { ...emptySection(), linkToPrevious: true }
  const original = copy(value), matches = findAll(value)
  assert.equal(matches.length, 8)
  assert.deepEqual(matches.map(match => match.target.cellBlockId ?? match.target.blockId), ['body', 'cell', 'header', 'footer', 'footnote-content', 'endnote-content', 'separator', 'dormant'])
  assert.equal(matches.filter(match => match.host?.story === 'header').length, 1)
  assert.equal(new Set(matches.map(match => match.key)).size, matches.length)
  assert.deepEqual(value, original)
})

test('denied paragraphs never reach the search Worker, and a denied unit starts no compute task', async () => {
  const value = fixture(), inputs = []
  value.permissionRules = [{ id: 'private', scope: 'paragraph', targetId: 'body', action: 'view', effect: 'deny', userIds: [] }]
  const options = { scope: 'body', permissionContext: permission, execution: 'worker', computeService: {
    async run(scopes) { inputs.push(scopes); return { ranges: new Uint32Array(0) } },
  } }
  await search.findDocumentContentMatchesAsync(value, 'alpha', options)
  assert.equal(inputs.length, 1)
  assert.ok(inputs[0].some(scope => scope.target.cellBlockId === 'cell'))
  assert.ok(inputs[0].every(scope => scope.target.blockId !== 'body'))
  value.permissionRules = [{ id: 'hidden', scope: 'document', action: 'view', effect: 'deny', userIds: [] }]
  assert.deepEqual(await search.findDocumentContentMatchesAsync(value, 'alpha', options), [])
  assert.equal(inputs.length, 1)
})

test.each(['readOnly', 'comments', 'forms'])('native %s protection retains readable hits but prevents every replacement', mode => {
  const value = fixture(), stale = findAll(value)
  value.metadata = { ...value.metadata, documentReviewProtection: { edit: mode, enforcement: '1' } }
  const before = copy(value), visible = findAll(value)
  assert.equal(visible.length, stale.length)
  assert.ok(visible.every(hit => !hit.replaceable && hit.reason))
  const result = search.prepareDocumentContentSearchReplacement(value, stale, 'new', permission)
  assert.deepEqual([result.changed, result.success, result.failure], [false, 0, stale.length])
  assert.deepEqual(result.model, before); assert.deepEqual(value, before)
})

test('selection-only search keeps previews inside the selected text and never recovers a missing endpoint to body start', () => {
  const value = fixture()
  value.blocks[0].runs[0].text = 'private alpha private'
  for (const selected of [selection('body', 8, 13), selection('body', 13, 8)]) {
    const [hit] = search.findDocumentContentMatches(value, 'alpha', { selection: selected })
    assert.equal(hit.preview, 'alpha')
    assert.equal(navigation.documentSearchMatchIndex([hit], selected), 0)
  }
  const range = { anchor: point('gone', 0), focus: point('body', 13) }
  assert.deepEqual(search.findDocumentContentMatches(value, 'alpha', { selection: range }), [])
})

test('an authorized match cannot expose a nearby view-denied inline object through its preview', () => {
  const value = fixture(), block = value.blocks[0], image = model.createRun('\uFFFC')
  image.metadata = { imageAtom: { version: 1, imageId: 'private-image', image: { src: '', alt: '', width: 20, height: 20 } } }
  block.runs = [model.createRun('before alpha '), image, model.createRun(' after')]
  value.permissionRules = [{ id: 'hide-inline', scope: 'entity', targetId: 'private-image', action: 'view', effect: 'deny', userIds: [] }]
  const options = { scope: 'body', permissionContext: permission }
  const hit = search.findDocumentContentMatches(value, 'alpha', options).find(hit => hit.target.blockId === 'body')
  assert.equal(hit.preview, 'alpha')
  assert.deepEqual(search.findDocumentContentMatches(value, '\uFFFC', options), [])
})

test('next and previous start outside the logical range in both drag directions', () => {
  const value = fixture()
  value.blocks = [paragraph('body', 'A A A A')]
  const matches = search.findDocumentContentMatches(value, 'A')
  for (const selected of [selection('body', 2, 5), selection('body', 5, 2)]) {
    assert.equal(navigation.adjacentDocumentSearchMatch(value, matches, selected, undefined, 1).start, 6)
    assert.equal(navigation.adjacentDocumentSearchMatch(value, matches, selected, undefined, -1).start, 0)
  }
})

test('legacy text-only header and note are queried through the normal scope migration without publishing it', () => {
  const value = fixture(); delete value.sectionHeaderFooters.first.storyContent
  delete value.footnotes.foot.content
  const before = copy(value), matches = findAll(value)
  assert.equal(matches.length, 8); assert.ok(matches.some(match => match.host?.kind === 'note' && match.host.noteId === 'foot'))
  assert.deepEqual(value, before)
})

test('current/body scopes and captured selection use their own host and table coordinates', () => {
  const value = fixture(), header = { kind: 'story', sectionId: 'first', story: 'header' }
  assert.equal(search.findDocumentContentMatches(value, 'alpha', { host: header }).length, 1)
  assert.equal(search.findDocumentContentMatches(value, 'alpha', { scope: 'body', host: header }).length, 2)
  const selected = search.findDocumentContentMatches(value, 'alpha', { scope: 'all', host: header, selection: selection('header', 0, 5) })
  assert.deepEqual(selected.map(match => match.host), [header])
  assert.equal(search.findDocumentContentMatches(value, 'alpha', { host: header, selection: selection('header', 1, 5) }).length, 0)
})

test('a field spanning several paragraphs marks every intersecting display result non-replaceable', () => {
  const value = { ...domain.createBlankDocument(), id: permission.documentId, blocks: [paragraph('start'), paragraph('middle'), paragraph('end'), paragraph('plain')] }
  fields.setDocumentTextFields(value.blocks[0], [{ id: 'field', field: 'REF', instruction: 'REF target', startOffset: 0, endBlockId: 'end', endOffset: 5 }])
  const matches = search.findDocumentContentMatches(value, 'alpha', { permissionContext: permission })
  assert.deepEqual(matches.map(match => match.replaceable), [false, false, false, true])
  const result = search.prepareDocumentContentSearchReplacement(value, matches, 'X', permission)
  assert.deepEqual([result.success, result.failure, result.changed], [1, 3, true])
  assert.equal(model.runText(result.model.blocks[3].runs), 'X')
  assert.deepEqual(result.model.blocks.slice(0, 3), value.blocks.slice(0, 3))
})

test('readonly results and linked current views are counted as failures while editable sources still replace', () => {
  const value = fixture(), section = paragraph('second', ''); section.type = 'sectionBreak'; section.runs = []
  value.blocks.push(section); value.sectionHeaderFooters.second = { ...emptySection(), linkToPrevious: true }
  const linked = search.findDocumentContentMatches(value, 'alpha', { host: { kind: 'story', sectionId: 'second', story: 'header' } })
  assert.equal(linked[0].replaceable, false)
  assert.deepEqual(search.prepareDocumentContentSearchReplacement(value, linked, 'X', permission).failure, 1)
  value.permissionRules = [{ id: 'body-lock', scope: 'paragraph', targetId: 'body', action: 'edit', effect: 'deny', userIds: [] }]
  const result = search.prepareDocumentContentSearchReplacement(value, findAll(value), 'X', permission)
  assert.deepEqual([result.success, result.failure], [7, 1])
  assert.equal(model.runText(result.model.blocks[0].runs), 'alpha')
})

test('view-denied ranges are absent and a matching replacement changes neither run identity nor author history', () => {
  const value = fixture(); value.permissionRules = [{ id: 'hidden', scope: 'paragraph', targetId: 'body', action: 'view', effect: 'deny', userIds: [] }]
  assert.equal(findAll(value).some(match => match.target.blockId === 'body'), false)
  delete value.permissionRules
  const original = copy(value), result = search.prepareDocumentContentSearchReplacement(value, findAll(value), 'alpha', permission)
  assert.deepEqual([result.success, result.failure, result.changed], [8, 0, false]); assert.deepEqual(result.model, original)
})

test('captured duplicate, overlapping and stale ranges reject the entire candidate before publication', () => {
  const value = fixture(), before = copy(value), matches = findAll(value)
  assert.throws(() => search.prepareDocumentContentSearchReplacement(value, [matches[0], matches[0]], 'X', permission), /重复/)
  assert.throws(() => search.prepareDocumentContentSearchReplacement(value, [{ ...matches[0], matchedText: 'other' }, matches[1]], 'X', permission), /过期/)
  const overlap = { ...matches[0], start: 1, matchedText: 'lpha' }; overlap.key = search.documentContentSearchMatchKey(overlap)
  assert.throws(() => search.prepareDocumentContentSearchReplacement(value, [matches[0], overlap], 'X', permission), /重叠/)
  assert.deepEqual(value, before)
})

test('reverse-ordered matches replace atomically and half of an emoji cannot enter the planner', () => {
  const value = { ...fixture(), blocks: [paragraph('body', '😀 app app')] }
  const matches = search.findDocumentContentMatches(value, 'app', { scope: 'body' })
  const result = search.prepareDocumentContentSearchReplacement(value, [...matches].reverse(), 'X', permission)
  assert.equal(model.runText(result.model.blocks[0].runs), '😀 X X')
  assert.equal(result.success, 2)
  const split = { ...matches[0], start: 0, end: 1, matchedText: '\ud83d' }
  split.key = search.documentContentSearchMatchKey(split)
  assert.throws(() => search.prepareDocumentContentSearchReplacement(value, [split], 'X', permission), /UTF-16/)
  assert.equal(model.runText(value.blocks[0].runs), '😀 app app')
})

test('temporary binding origins retain separate host coordinates and propagate once after all source replacements', () => {
  const value = fixture(), dataBinding = { storeItemID: '{STORE}', xpath: '/person/name' }
  controls.createDocumentContentControl(value, { id: 'source', type: 'richText', blockId: 'body', startOffset: 0, endOffset: 5, temporary: true, dataBinding })
  controls.createDocumentContentControl(value, { id: 'header-source', type: 'richText', blockId: 'header', startOffset: 0, endOffset: 5, temporary: true, dataBinding })
  controls.createDocumentContentControl(value, { id: 'peer', type: 'richText', blockId: 'footer', startOffset: 0, endOffset: 5, dataBinding })
  const matches = findAll(value).filter(match => ['body', 'header'].includes(match.target.blockId))
  const result = search.prepareDocumentContentSearchReplacement(value, matches, 'new', permission)
  assert.equal(result.success, 2)
  assert.equal(result.model.contentControls.some(control => control.id === 'source' || control.id === 'header-source'), false)
  assert.equal(hostText(result.model, { kind: 'story', sectionId: 'first', story: 'footer' }), 'new')
  assert.equal(controls.contentControlText(result.model, result.model.contentControls.find(control => control.id === 'peer')), 'new')
})

test('a binding peer permission failure leaves every body/story and control untouched', () => {
  const value = fixture(), dataBinding = { storeItemID: '{STORE}', xpath: '/person/name' }
  for (const [id, blockId] of [['source', 'body'], ['peer', 'header']]) controls.createDocumentContentControl(value, { id, type: 'richText', blockId, startOffset: 0, endOffset: 5, dataBinding })
  value.permissionRules = [{ id: 'peer-lock', scope: 'paragraph', targetId: 'header', action: 'edit', effect: 'deny', userIds: [] }]
  const before = copy(value)
  assert.throws(() => search.prepareDocumentContentSearchReplacement(value, findAll(value).filter(match => match.target.blockId === 'body'), 'X', permission), /permission denied/)
  assert.deepEqual(value, before)
})

test('facade replacement commits every source host in one history entry and restores input on undo/redo', () => {
  const { studio, document } = open(), initial = copy(document.getModel()), input = selection('body', 2)
  document.setInputSelection(input)
  const before = studio.editor.history.units[document.id].undo.length
  const result = document.replaceMatches('alpha', 'Z', { scope: 'all' })
  assert.deepEqual([result.success, result.failure, result.changed], [8, 0, true])
  assert.equal(studio.editor.history.units[document.id].undo.length, before + 1)
  assert.equal(document.findMatches('alpha', { scope: 'all' }).length, 0)
  assert.equal(document.findMatches('Z', { scope: 'all' }).length, 8)
  document.undo(); assert.deepEqual(document.getModel().blocks, initial.blocks)
  assert.deepEqual(document.getInputState().location.selection, input)
  document.redo(); assert.equal(document.findMatches('Z', { scope: 'all' }).length, 8)
  assert.deepEqual(document.getInputState().location.selection, result.selection)
})

test('a single public range uses the encoded stream around a table and preserves the result host', () => {
  const { document } = open(), host = { kind: 'story', sectionId: 'first', story: 'header' }
  const index = publicBody.documentPublicBodyIndex(document.getModel(), host), position = index.positions.find(position => position.block.id === 'header')
  const segmentId = segments.documentSegmentIdForHost(document.getModel(), host)
  const result = document.replaceMatches('alpha', 'HEAD', { range: { startOffset: position.start, endOffset: position.end, segmentId } })
  assert.deepEqual([result.success, result.failure], [1, 0]); assert.deepEqual(result.host, host)
  assert.equal(hostText(document.getModel(), host), 'HEAD')
  assert.equal(document.findMatches('alpha', { scope: 'body' }).length, 2)
})

test('parameter changes in BeforeCommandExecute cannot redirect a captured query or match list', () => {
  for (const change of [params => { params.query.findString = 'other' }, params => { params.matches[0].matchedText = 'other' }]) {
    const { studio, document } = open(), before = copy(document.getModel())
    const listener = studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === commands.DOCUMENT_SEARCH_REPLACE_COMMAND) change(event.params) })
    assert.throws(() => document.replaceMatches('alpha', 'X', { scope: 'all', matches: document.findMatches('alpha', { scope: 'all' }) }))
    assert.deepEqual(document.getModel(), before); listener.dispose()
  }
})

test('Before content edits, input navigation and a same-ID reopen reject the old replacement owner', () => {
  for (const action of ['edit', 'navigate', 'reopen']) {
    const { studio, document } = open(); document.setInputSelection(selection('body', 1))
    const listener = studio.events.addEvent('BeforeCommandExecute', event => {
      if (event.id !== commands.DOCUMENT_SEARCH_REPLACE_COMMAND) return
      if (action === 'edit') document.executeCommand({ id: 'doc.command.insert-text', text: '!' }, selection('body', 0))
      else if (action === 'navigate') document.setInputSelection(selection('body', 4))
      else { studio.disposeUnit(document.id); studio.createDocument({ ...fixture(), name: 'New owner' }) }
    })
    assert.throws(() => document.replaceMatches('alpha', 'X', { scope: 'all' }))
    assert.equal(document.isDisposed, action === 'reopen')
    const current = action === 'reopen' ? new FDocument(studio, document.id) : document
    assert.equal(current.findMatches('X', { scope: 'all' }).length, 0); listener.dispose()
  }
})

test('CommandExecuted observer navigation invalidates selectionCurrent and keeps the newer location', () => {
  const { studio, document } = open(), destination = selection('footer', 1), host = { kind: 'story', sectionId: 'first', story: 'footer' }
  document.setInputSelection(selection('body', 0))
  studio.events.addEvent('CommandExecuted', event => { if (event.id === commands.DOCUMENT_SEARCH_REPLACE_COMMAND) document.setInputSelection(destination, undefined, host) })
  const result = document.replaceMatches('alpha', 'longer', { scope: 'all' })
  assert.equal(result.changed, true); assert.equal(result.selectionCurrent, false)
  assert.deepEqual(document.getInputState().location.selection, destination)
  assert.deepEqual(document.getInputState().location.host, host)
})

test('navigation orders hosts with no current hit and ignores page affinity when recognizing a selected match', () => {
  const value = fixture(), matches = findAll(value), current = copy(selection('body', 0, 5))
  current.anchor.pageAffinity = 2; current.focus.pageAffinity = 2
  assert.equal(navigation.documentSearchMatchIndex(matches, current), 0)
  assert.equal(navigation.adjacentDocumentSearchMatch(value, matches, current, undefined, 1).target.cellBlockId, 'cell')
  const footerHost = { kind: 'story', sectionId: 'first', story: 'firstPageHeader' }
  const emptyScope = hosts.documentModelForBlockHost(value, footerHost), target = model.textTargets(emptyScope)[0]
  const next = navigation.adjacentDocumentSearchMatch(value, matches, { anchor: { ...target, offset: 0 }, focus: { ...target, offset: 0 } }, footerHost, 1)
  assert.equal(next.host.kind, 'note'); assert.equal(next.host.noteKind, 'footnote')
})
