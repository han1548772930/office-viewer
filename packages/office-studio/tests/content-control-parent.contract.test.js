import { documentContentControlPermissionTargets } from '../src/features/document/permissions/content-control-permissions.ts'
import { documentControlBlockOwners } from '../src/features/document/model/content-control-owner.ts'
import { assertDocumentOformFieldRole } from '../src/features/document/permissions/document-oform-field-roles.ts'
import { contentControlValueCommandState } from '../src/features/document/commands/content-control-command-state.ts'
import assert from 'node:assert/strict'
import { test } from 'vitest'

// S19 drafts only. No browser, Office or performance acceptance is implied.
import * as domain from '../src/domain/model.ts'
import * as modelUtils from '../src/features/document/model/document-model.ts'
import * as controls from '../src/features/document/services/content-controls.ts'
import * as interaction from '../src/features/document/controllers/content-control-interaction.ts'
import * as sourceOrder from '../src/features/document/model/content-control-source-order.ts'
import * as codec from '../src/api/document-body-codec.ts'
import { FDocument } from '../src/api/facade.ts'
import { OfficeStudio } from '../src/api/office-studio.ts'
const api = { FDocument, OfficeStudio }

const copy = value => structuredClone(value)
const order = value => ({ univerBodySdtOrder: { version: 1, order: value } })
const selection = (start, end = start, target = { blockId: 'p' }) =>
  ({ anchor: { ...target, offset: start }, focus: { ...target, offset: end } })
function fixture() {
  const source = domain.createBlankDocument(); source.id = 'parent-order'; source.blocks[0].id = 'p'; source.blocks[0].runs[0].text = 'NAME'
  source.contentControls = [
    { id: 'm-outer', type: 'group', blockId: 'p', startOffset: 0, endOffset: 4, metadata: order(30) },
    { id: 'z-inner', type: 'richText', blockId: 'p', startOffset: 0, endOffset: 4, metadata: order(10) },
    { id: 'a-middle', type: 'group', blockId: 'p', startOffset: 0, endOffset: 4, metadata: order(20) },
  ]
  return source
}
const parent = (source, id = 'z-inner', host, page) => interaction.documentContentControlParentSelection(source, id, host, page)
function rawBody() {
  return { dataStream: 'NAME\r\n', paragraphs: [{ startIndex: 4 }], customRanges: [
    { rangeId: 'link', rangeType: 0, startIndex: 0, endIndex: 3, properties: { url: 'https://example.test' } },
    ...['z-inner', 'a-middle', 'm-outer'].map((id, index) => ({ rangeId: id, rangeType: 2, startIndex: 0, endIndex: 3,
      properties: { kind: index ? 'group' : 'richText', placement: 'inline' } })),
  ] }
}

test('three equal imported ranges navigate by original source order despite local ID and array sorting', () => {
  const source = fixture(), before = copy(source)
  assert.equal(controls.selectedDocumentContentControlForSelection(source, selection(2)).id, 'z-inner')
  assert.deepEqual(parent(source), { controlId: 'a-middle', selection: selection(0, 4) })
  assert.deepEqual(parent(source, 'a-middle'), { controlId: 'm-outer', selection: selection(0, 4) })
  assert.equal(parent(source, 'm-outer'), undefined)
  source.contentControls.reverse()
  assert.equal(parent(source).controlId, 'a-middle')
  source.contentControls.reverse()
  assert.deepEqual(source, before)
})

test('explicit parent identity overrides equal-range provenance and an invalid explicit parent cannot fall back', () => {
  const source = fixture(), child = source.contentControls.find(control => control.id === 'z-inner')
  child.parentId = 'm-outer'
  assert.equal(parent(source).controlId, 'm-outer')
  source.contentControls.find(control => control.id === 'm-outer').metadata = order(0)
  assert.equal(parent(source).controlId, 'm-outer')
  child.parentId = 'missing'
  assert.equal(parent(source), undefined)
})

test('missing, invalid and duplicated provenance never manufacture an equal-range parent', () => {
  const source = fixture()
  source.contentControls.forEach(control => { delete control.metadata })
  assert.equal(parent(source), undefined)
  source.contentControls.forEach(control => { control.metadata = order(1) })
  assert.equal(sourceOrder.documentContentControlSourceOrders(source.contentControls).size, 0)
  assert.equal(parent(source), undefined)
  for (const value of [null, [], {}, { version: 2, order: 1 }, { version: 1, order: -1 },
    { version: 1, order: 1.5 }, { version: 1, order: '1' }, { version: 1, order: Number.MAX_SAFE_INTEGER + 1 }]) {
    assert.equal(sourceOrder.readDocumentContentControlSourceOrder(value), undefined)
  }
  assert.equal(sourceOrder.readDocumentContentControlSourceOrder({ version: 1, order: 0 }), 0)
  source.contentControls[0].startOffset = 0; source.contentControls[0].endOffset = 4
  source.contentControls[1].startOffset = 1; source.contentControls[1].endOffset = 3
  source.contentControls[2].startOffset = 1; source.contentControls[2].endOffset = 3
  assert.equal(parent(source).controlId, 'm-outer', 'strict containment is still a valid parent')
})

test('strict native note-boundary containment chooses the nearest parent even when visible offsets have equal widths', () => {
  const source = fixture()
  const note = id => ({ ...modelUtils.createRun(''), id, metadata: { note: { type: 'footnote', noteId: id } } })
  source.blocks[0].runs = [modelUtils.createRun('L'), note('n1'), note('n2'), modelUtils.createRun('R')]
  source.contentControls.forEach(control => { control.startOffset = 1; control.endOffset = 1; delete control.metadata })
  Object.assign(source.contentControls[0], { startNoteReferenceCount: 0, endNoteReferenceCount: 2 })
  Object.assign(source.contentControls[1], { startNoteReferenceCount: 1, endNoteReferenceCount: 1 })
  Object.assign(source.contentControls[2], { startNoteReferenceCount: 0, endNoteReferenceCount: 1 })
  assert.equal(parent(source).controlId, 'a-middle')
  assert.equal(parent(source, 'a-middle').controlId, 'm-outer')
})

test('body provenance stays independent of header controls whose source indices happen to match', () => {
  const source = fixture(), header = modelUtils.createParagraph('NAME'); header.id = 'header-p'
  source.sectionHeaderFooters = { first: { header: 'NAME', footer: '', firstPageHeader: '', firstPageFooter: '', evenPageHeader: '', evenPageFooter: '',
    differentFirstPage: false, differentOddEven: false, linkToPrevious: false,
    storyContent: { header: { blocks: [header], runs: copy(header.runs), paragraphs: [{ startOffset: 0, endOffset: 4, style: {} }] } } } }
  source.contentControls.push(...source.contentControls.map(control => ({ ...copy(control), id: 'header-' + control.id, blockId: header.id })))
  const host = { kind: 'story', sectionId: 'first', story: 'header' }
  assert.equal(parent(source).controlId, 'a-middle')
  assert.equal(parent(source, 'header-z-inner', host).controlId, 'header-a-middle')
  assert.equal(controls.selectedDocumentContentControlForSelection(source, selection(2)).id, 'z-inner')
})

test('a checkbox inside an equal-range group updates its glyph and both ranges without treating its ancestor as a nested child', () => {
  const source = fixture()
  source.blocks[0].runs[0].text = '☐'
  source.contentControls = [
    { id: 'wrapper', type: 'group', blockId: 'p', startOffset: 0, endOffset: 1 },
    { id: 'check', type: 'checkbox', parentId: 'wrapper', blockId: 'p', startOffset: 0, endOffset: 1, checked: false, value: 'false' },
  ]
  controls.setDocumentContentControlChecked(source, 'check', true)
  assert.equal(modelUtils.runText(source.blocks[0].runs), '☒')
  assert.equal(source.contentControls.find(control => control.id === 'check').checked, true)
  assert.deepEqual(source.contentControls.map(control => [control.id, control.startOffset, control.endOffset]), [['wrapper', 0, 1], ['check', 0, 1]])
  const before = copy(source)
  assert.throws(() => controls.setDocumentContentControlValue(source, 'wrapper', 'removed child'), /nested control|does not accept text/)
  assert.deepEqual(source, before)
})

test('header and note table parents preserve their host coordinates and requested page affinity', () => {
  for (const host of [{ kind: 'story', sectionId: 'first', story: 'header' }, { kind: 'note', noteKind: 'footnote', noteId: 'note' }]) {
    const source = fixture(), block = source.blocks[0], table = modelUtils.createParagraph()
    table.id = 'host-table'; table.type = 'table'; table.runs = []
    table.metadata.table = { rows: [{ id: 'host-row', cells: [{ id: 'host-cell', blocks: [block], rowSpan: 1, colSpan: 1, style: {} }] }] }
    const content = { blocks: [table], runs: copy(block.runs), paragraphs: [{ startOffset: 0, endOffset: 4, style: {} }] }
    source.blocks = [modelUtils.createParagraph('Body')]
    if (host.kind === 'story') source.sectionHeaderFooters = { first: { header: 'NAME', footer: '', firstPageHeader: '', firstPageFooter: '', evenPageHeader: '', evenPageFooter: '',
      differentFirstPage: false, differentOddEven: false, linkToPrevious: false, storyContent: { header: content } } }
    else source.footnotes = { note: { id: 'note', text: 'NAME', content } }
    const before = copy(source), target = { blockId: table.id, row: 0, col: 0, cellBlockId: block.id, pageAffinity: 5 }
    assert.deepEqual(parent(source, 'z-inner', host, 5), { controlId: 'a-middle', selection: selection(0, 4, target) })
    assert.deepEqual(source, before)
    for (const page of [-1, 0.5, Number.MAX_SAFE_INTEGER + 1]) assert.equal(parent(source, 'z-inner', host, page), undefined)
  }
})

test('table-row parent selections carry page affinity on both text points and the structural view', () => {
  const source = fixture(), paragraphs = [source.blocks[0], modelUtils.createParagraph('NEXT')]; paragraphs[1].id = 'p-next'
  const table = modelUtils.createParagraph(); table.id = 'row-table'; table.type = 'table'; table.runs = []
  table.metadata.table = { rows: paragraphs.map((block, index) => ({ id: 'r' + index,
    cells: [{ id: 'c' + index, blocks: [block], rowSpan: 1, colSpan: 1, style: {} }] })) }
  source.blocks = [table]
  source.contentControls = [
    { id: 'row-parent', type: 'group', blockId: 'p', startOffset: 0, endOffset: 4, tableRowRange: { tableId: table.id, rowIds: ['r0', 'r1'] } },
    { id: 'row-child', type: 'group', blockId: 'p-next', startOffset: 0, endOffset: 4, parentId: 'row-parent',
      tableRowRange: { tableId: table.id, rowIds: ['r1'] } },
  ]
  const result = parent(source, 'row-child', undefined, 7)
  assert.equal(result.controlId, 'row-parent'); assert.equal(result.selection.anchor.pageAffinity, 7)
  assert.equal(result.selection.focus.pageAffinity, 7); assert.equal(result.selection.tableSelection.pageAffinity, 7)
})

test('a value focus token cannot match a properties request at the same logical range and input generation', () => {
  const source = fixture(), selected = selection(0, 4)
  const input = { valid: true, modelRevision: 4, generation: 7, marks: {}, location: { kind: 'body', selection: selected } }
  const request = { source, controlId: 'z-inner', selection: selected, inputSession: input, mode: 'value' }
  const token = interaction.captureDocumentContentControlFocusToken(request, input)
  assert.ok(token); assert.equal(interaction.documentContentControlFocusTokenMatchesRequest(token, { ...request }), true)
  assert.equal(interaction.documentContentControlFocusTokenMatchesRequest(token, { ...request, mode: 'properties' }), false)
  assert.equal(interaction.documentContentControlFocusTokenMatchesRequest(token, { ...request, mode: undefined }), true)
})

test('public decoding records all custom-range indices and rejects malformed persisted ordering', () => {
  const decoded = codec.decodeDocumentBody(rawBody())
  assert.deepEqual(decoded.contentControls.map(control => [control.id, sourceOrder.documentContentControlSourceOrder(control)]),
    [['z-inner', 1], ['a-middle', 2], ['m-outer', 3]])
  for (const value of [null, [], {}, { version: 2, order: 1 }, { version: 1, order: -1 }, { version: 1, order: 1.5 }, { version: 1, order: '1' }]) {
    const body = rawBody(); body.customRanges[1].officeStudio = { version: 1, metadata: { univerBodySdtOrder: value } }
    assert.throws(() => codec.decodeDocumentBody(body), /来源顺序/)
  }
})

test('public facade save and reopen preserve implicit parent navigation after customRanges are reordered', () => {
  const decoded = codec.decodeDocumentBody(rawBody()), source = domain.createBlankDocument()
  source.id = 'public-parent-order'; source.blocks = decoded.content.blocks; source.contentControls = decoded.contentControls
  const studio = new api.OfficeStudio({ document: source }); studio.activateDocument(source.id)
  let reopened
  try {
    const document = new api.FDocument(studio, source.id), saved = copy(document.save())
    saved.body.customRanges.reverse()
    reopened = new api.OfficeStudio({ document: saved }); reopened.activateDocument(source.id)
    const model = new api.FDocument(reopened, source.id).getModel()
    assert.deepEqual(model.contentControls.map(control => [control.id, sourceOrder.documentContentControlSourceOrder(control)]).sort(),
      [['a-middle', 2], ['m-outer', 3], ['z-inner', 1]])
    assert.equal(parent(model).controlId, 'a-middle'); assert.equal(parent(model, 'a-middle').controlId, 'm-outer')
    assert.equal(parent(model, 'm-outer'), undefined)
    assert.equal(studio.editor.history.units[source.id]?.undo.length ?? 0, 0)
    assert.equal(reopened.editor.history.units[source.id]?.undo.length ?? 0, 0)
  } finally { studio.dispose(); reopened?.dispose() }
})

test('parent selection rejects duplicate identities, self links and longer equal-bounds cycles before publishing page affinity', () => {
  for (const id of ['z-inner', 'a-middle']) {
    const source = fixture()
    source.contentControls.push(copy(source.contentControls.find(control => control.id === id)))
    assert.equal(parent(source, 'z-inner', undefined, 2), undefined)
  }
  const source = fixture(), [outer, child, middle] = source.contentControls
  child.parentId = child.id
  assert.equal(parent(source), undefined)
  child.parentId = middle.id; middle.parentId = outer.id; outer.parentId = child.id
  assert.equal(parent(source), undefined)
  delete child.parentId
  assert.equal(parent(source), undefined)
  delete outer.parentId
  assert.equal(parent(source, child.id, undefined, 3).selection.focus.pageAffinity, 3)
})

test('selection and value recovery resolve duplicate IDs inside the active story only', () => {
  const source = fixture(), header = modelUtils.createParagraph('HEAD'); header.id = 'header-p'
  source.sectionHeaderFooters = { first: { header: 'HEAD', footer: '', firstPageHeader: '', firstPageFooter: '', evenPageHeader: '', evenPageFooter: '',
    differentFirstPage: false, differentOddEven: false, linkToPrevious: false,
    storyContent: { header: { blocks: [header], runs: copy(header.runs), paragraphs: [{ startOffset: 0, endOffset: 4, style: {} }] } } } }
  source.contentControls.unshift(...source.contentControls.map(item => ({ ...copy(item), blockId: header.id })))
  const host = { kind: 'story', sectionId: 'first', story: 'header' }, controlId = 'z-inner'
  assert.equal(parent(source, controlId).selection.focus.blockId, 'p')
  assert.equal(parent(source, controlId, host, 3).selection.anchor.pageAffinity, 3)
  for (const active of [undefined, host]) {
    const range = interaction.documentContentControlSelectionForId(source, controlId, active)
    assert.equal(range.anchor.blockId, active ? 'header-p' : 'p')
    assert.deepEqual(interaction.documentContentControlSelectionAfterValueEdit({ source, controlId, host: active }, copy(source)), range)
  }
  source.contentControls.push(copy(source.contentControls.find(item => item.blockId === 'p' && item.id === controlId)))
  assert.equal(interaction.documentContentControlSelectionForId(source, controlId), undefined)
  assert.equal(interaction.documentContentControlSelectionAfterValueEdit({ source, controlId }, copy(source)), undefined)
  assert.equal(interaction.documentContentControlSelectionForId(source, controlId, host).anchor.blockId, 'header-p')
})

test('property and picture requests retain the selected host object and reject ambiguous identities', () => {
  const source = fixture(), active = source.contentControls[1]
  const other = { ...copy(active), blockId: 'stored-header', type: 'picture' }
  source.contentControls.unshift(other)
  assert.equal(controls.selectedDocumentContentControlForSelection(source, selection(2), active.id), active)
  assert.equal(interaction.documentContentControlInHost(source, active.id), active)
  source.contentControls.push(copy(active))
  assert.equal(controls.selectedDocumentContentControlForSelection(source, selection(2), active.id), undefined)
  assert.equal(interaction.documentContentControlInHost(source, active.id), undefined)
})


test('id-only writes require one control in the indicated host even if another host has the first match', () => {
  const source = fixture(), header = modelUtils.createParagraph('HEAD'); header.id = 'header-p'
  source.sectionHeaderFooters = { first: { header: 'HEAD', footer: '', firstPageHeader: '', firstPageFooter: '', evenPageHeader: '', evenPageFooter: '',
    differentFirstPage: false, differentOddEven: false, linkToPrevious: false,
    storyContent: { header: { blocks: [header], runs: copy(header.runs), paragraphs: [{ startOffset: 0, endOffset: 4, style: {} }] } } } }
  const host = { kind: 'story', sectionId: 'first', story: 'header' }, controlId = 'z-inner'
  const command = { id: 'doc.command.set-content-control-value', params: { controlId, value: 'NEXT' } }
  const body = source.contentControls[1], other = { ...copy(body), blockId: header.id }
  source.contentControls = [other]
  assert.equal(contentControlValueCommandState(source, command).available, false)
  assert.equal(contentControlValueCommandState(source, command, { host }).available, true)
  for (const ordered of [[other, body], [body, other], [body, copy(body)]]) {
    source.contentControls = ordered
    const before = copy(source)
    assert.equal(controls.getDocumentContentControl(source, controlId), undefined)
    assert.equal(contentControlValueCommandState(source, command, { host }).available, false)
    assert.equal(contentControlValueCommandState(source, command).available, false)
    assert.throws(() => controls.setDocumentContentControlValue(source, controlId, 'NEXT'))
    assert.deepEqual(source, before)
  }
})


test('a unique control cannot resolve colliding block owners by the order of stored stories', () => {
  const source = fixture(), header = copy(source.blocks[0])
  source.contentControls = [source.contentControls[1]]
  source.sectionHeaderFooters = { first: { header: 'NAME', footer: '', firstPageHeader: '', firstPageFooter: '', evenPageHeader: '', evenPageFooter: '',
    differentFirstPage: false, differentOddEven: false, linkToPrevious: false,
    storyContent: { header: { blocks: [header], runs: copy(header.runs), paragraphs: [{ startOffset: 0, endOffset: 4, style: {} }] } } } }
  const command = { id: 'doc.command.set-content-control-value', params: { controlId: 'z-inner', value: 'next' } }
  const before = copy(source)
  for (const host of [undefined, { kind: 'story', sectionId: 'first', story: 'header' }]) {
    assert.equal(contentControlValueCommandState(source, command, { host }).available, false)
  }
  assert.throws(() => controls.setDocumentContentControlValue(source, 'z-inner', 'next'), /块身份/)
  assert.deepEqual(source, before)
  delete source.sectionHeaderFooters
  source.blocks.push(header)
  assert.throws(() => controls.removeDocumentContentControl(source, 'z-inner'), /块身份/)
  assert.equal(source.contentControls.length, 1)
})

test('OFORM inherited permissions cannot skip a missing or ambiguous role owner', () => {
  const model = fixture(), [parent, child] = model.contentControls
  const actor = { documentId: model.id, userId: 'one', oformRoles: ['reviewer'] }
  parent.metadata.nativeOformRole = { role: 'reviewer' }
  child.parentId = parent.id
  assert.doesNotThrow(() => assertDocumentOformFieldRole(model, child, actor))
  model.contentControls.push({ ...copy(parent), metadata: { nativeOformRole: { role: 'author' } } })
  assert.throws(() => assertDocumentOformFieldRole(model, child, actor))
  model.contentControls = [child]
  assert.throws(() => assertDocumentOformFieldRole(model, child, actor))
})

test('range validation and OFORM reject cross-story ancestry before changing any wrappers', () => {
  const model = fixture(), [parent, child] = model.contentControls
  model.contentControls = [parent, child]
  child.parentId = parent.id
  const actor = { documentId: model.id, userId: 'one', oformRoles: ['reviewer'] }
  parent.metadata.nativeOformRole = { role: 'reviewer' }
  const header = modelUtils.createParagraph('NAME')
  header.id = 'header-text'
  model.sectionHeaderFooters = { first: { storyContent: { header: { blocks: [header] } } } }
  parent.blockId = header.id
  const before = copy(model)
  assert.throws(() => assertDocumentOformFieldRole(model, child, actor))
  assert.throws(() => controls.validateDocumentContentControlRanges(model))
  assert.throws(() => documentControlBlockOwners(model, [{ ...child, blockRange: { blockIds: [child.blockId, header.id] } }]))
  assert.throws(() => documentControlBlockOwners(model, [{ ...child, tableRowRange: { tableId: header.id } }]))
  assert.deepEqual(model, before)
  child.blockId = header.id
  const owners = documentControlBlockOwners(model, [child, parent])
  assert.equal(owners.get(child), owners.get(parent))
  assert.equal(owners.get(parent).story, 'header')
  assert.doesNotThrow(() => assertDocumentOformFieldRole(model, child, actor))
})

test('structural range validation rejects duplicate controls and duplicated target blocks without choosing a first owner', () => {
  const model = fixture()
  model.contentControls = [model.contentControls[1]]
  assert.doesNotThrow(() => controls.validateDocumentContentControlRanges(model))
  model.contentControls.push(copy(model.contentControls[0]))
  assert.throws(() => controls.validateDocumentContentControlRanges(model), /Duplicate content control/)
  model.contentControls.pop()
  model.blocks.push(copy(model.blocks[0]))
  assert.throws(() => controls.validateDocumentContentControlRanges(model), /块身份/)
  assert.throws(() => controls.assertDocumentContentControlValueEditable(model, 'z-inner'), /块身份/)
  assert.throws(() => controls.assertDocumentRepeatingSectionItemEditable(model, 'z-inner', 'duplicate'), /块身份/)
})


test('inactive linked header control reads its own stored paragraphs and keeps edit restrictions', () => {
  const model = fixture()
  model.blocks.push({ ...modelUtils.createParagraph(''), type: 'sectionBreak', id: 'second' })
  const header = (id, text, linked) => {
    const block = { ...modelUtils.createParagraph(text), id }
    return { header: text, linkToPrevious: linked, storyContent: { header: { runs: block.runs, blocks: [block] } } }
  }
  model.sectionHeaderFooters = { first: header('shown', 'X', false), second: header('stored', 'NAME', true) }
  const child = model.contentControls[1]
  child.blockId = 'stored'
  model.contentControls = [child]
  const before = copy(model)
  assert.equal(controls.contentControlText(model, child), 'NAME')
  assert.doesNotThrow(() => controls.validateDocumentContentControlRanges(model))
  assert.throws(() => controls.assertDocumentContentControlValueEditable(model, child.id))
  assert.deepEqual(model, before)
  child.endOffset = 5
  assert.throws(() => controls.validateDocumentContentControlRanges(model))
})


test('inline form permissions follow cumulative source ranks around adjacent empty note references', () => {
  const source = fixture(), control = source.contentControls[1]
  const run = (id, text) => ({ ...modelUtils.createRun(text), id, metadata: { noteReference: { kind: 'footnote', noteId: id } } })
  source.blocks[0].runs = [run('visible', '1'), run('first', ''), run('second', ''), modelUtils.createRun('B')]
  source.footnotes = Object.fromEntries(['visible', 'first', 'second'].map(id => [id, { id, referenceRunId: id, text: id }]))
  const targets = (start, end) => documentContentControlPermissionTargets(source, { ...control, startOffset: 1, endOffset: 1,
    startNoteReferenceCount: start, endNoteReferenceCount: end }).filter(target => target.scope === 'entity'
      && target.id.startsWith('footnote:')).map(target => target.id)
  const before = copy(source)
  assert.deepEqual(targets(1, 2), ['footnote:first'])
  assert.deepEqual(targets(2, 3), ['footnote:second'])
  assert.deepEqual(targets(1, 3), ['footnote:first', 'footnote:second'])
  assert.deepEqual(targets(2, 2), [])
  assert.throws(() => targets(0, 2))
  assert.throws(() => targets(3, 1))
  assert.deepEqual(source, before)
})
