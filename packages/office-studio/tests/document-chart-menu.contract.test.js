// Deferred model/menu contracts for the final unified validation queue.
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, createTable, runText } from '../src/features/document/model/document-model.ts'
import { documentChartMenuState } from '../src/components/document/document-chart-menu.ts'
import { DOCUMENT_STRUCTURED_PARAGRAPH_MENU_MOUNTS, documentStructuredMountedMenuItems } from '../src/components/document/document-structure-ribbon.ts'
import { DOCUMENT_CHART_UI_COMMANDS as UI, documentChartUiRangeAtSelection, resolveDocumentChartUiTarget } from '../src/api/document-chart-ui-commands.ts'
import { documentPublicBodyIndex } from '../src/api/document-public-body.ts'
import { normalizeDocumentCharts, setDocumentChartAtom } from '../src/features/document/charts/document-chart-model.ts'
import { drawingAffineFromFrame } from '../src/domain/drawing-affine.ts'

function fixture(text = 'Paragraph source', following) {
  const model = createBlankDocument(); model.id = 'chart-menu-document'
  const paragraph = { ...createParagraph(text), id: 'chart-menu-paragraph' }
  model.blocks = [paragraph, ...(following ? [following] : [])]
  const point = { blockId: paragraph.id, offset: Math.min(3, text.length) }, selection = { anchor: point, focus: point },
    permission = { documentId: model.id, userId: 'menu-member' }
  return { model, paragraph, selection, permission,
    state: () => documentChartMenuState(model, selection, undefined, paragraph.id, permission) }
}

test('the five fixed chart mounts have usable public operations and the release ordering', () => {
  const state = fixture(), chartInsertion = state.state(), expected = ['layout-below', 'content-insert', 'empty-paragraph', 'quick-insert', 'quick-insert-below']
  assert.equal(chartInsertion.disabled, false)
  const found = []
  for (const mount of DOCUMENT_STRUCTURED_PARAGRAPH_MENU_MOUNTS) {
    const items = documentStructuredMountedMenuItems({ paragraphId: state.paragraph.id, disabled: false, chartInsertion }, mount),
      index = items.findIndex(item => item.commandId === UI.insert), chart = items[index]
    if (index < 0) continue
    found.push(mount)
    assert.equal(chart.disabled, false); assert.equal(chart.params.insertRange.collapsed, true)
    assert.equal(chart.order, mount === 'empty-paragraph' ? 5.5 : mount.startsWith('quick') ? 1.5 : 4.5)
    const image = items.findIndex(item => item.id.endsWith('-image'))
    assert.equal(index > image, mount === 'empty-paragraph' || mount.startsWith('quick'))
  }
  assert.deepEqual(found, expected)
})

test('a below range resolves to the next actual paragraph without changing either paragraph', () => {
  const following = { ...createParagraph('Following text'), id: 'chart-menu-following' }, state = fixture('Original', following), before = JSON.stringify(state.model),
    range = state.state().below, target = resolveDocumentChartUiTarget(state.model, 'insert', { insertRange: range })
  assert.equal(target.selection.focus.blockId, following.id); assert.equal(target.selection.focus.offset, 0)
  assert.equal(target.insertAfterBlockId, undefined); assert.equal(JSON.stringify(state.model), before)
})

for (const text of ['', 'Original']) test(`the final ${text ? 'text' : 'empty'} paragraph has a real deferred below boundary`, () => {
  const state = fixture(text), before = JSON.stringify(state.model), menu = state.state(),
    target = resolveDocumentChartUiTarget(state.model, 'insert', { insertRange: menu.below })
  assert.equal(menu.disabled, false); assert.equal(target.insertAfterBlockId, state.paragraph.id)
  assert.equal(target.selection, undefined); assert.equal(JSON.stringify(state.model), before)
})

test('protecting a following paragraph disables only the below range', () => {
  const following = { ...createParagraph('Restricted following'), id: 'chart-restricted-following' }, state = fixture('Open current', following)
  state.model.permissionRules = [{ id: 'chart-following-denied', scope: 'paragraph', targetId: following.id, action: 'edit', effect: 'deny', userIds: ['menu-member'] }]
  const menu = state.state()
  assert.equal(menu.disabled, false); assert.ok(menu.current); assert.equal(menu.below, undefined); assert.ok(menu.belowReason)
})

test('expanded text, auxiliary hosts, structured text and table cell targets cannot open canonical chart insertion', () => {
  const state = fixture()
  assert.equal(documentChartMenuState(state.model, { anchor: state.selection.anchor, focus: { ...state.selection.focus, offset: 4 } },
    undefined, state.paragraph.id, state.permission).disabled, true)
  assert.equal(documentChartMenuState(state.model, state.selection, { kind: 'note', noteKind: 'footnote', noteId: 'missing' },
    state.paragraph.id, state.permission).disabled, true)
  const wrapper = { ...createParagraph(), id: 'chart-menu-code', type: 'code', runs: [], children: [state.paragraph], code: {
    language: 'plaintext', showLineNumbers: true, tabSize: 4, wrap: true } }
  state.model.blocks = [wrapper]
  const range = documentChartUiRangeAtSelection(state.model, state.selection)
  assert.equal(resolveDocumentChartUiTarget(state.model, 'insert', { insertRange: range }), undefined)
  assert.equal(state.state().disabled, true)
  const table = createTable(2, 2), cell = table.rows[0].cells[0].blocks[0]
  state.model.blocks = [{ ...createParagraph(), id: 'chart-menu-table', type: 'table', runs: [], metadata: { table } }]
  const point = { blockId: 'chart-menu-table', row: 0, col: 0, cellBlockId: cell.id, offset: 0 }, selection = { anchor: point, focus: point }
  assert.equal(documentChartMenuState(state.model, selection, undefined, 'chart-menu-table', state.permission).disabled, true)
})

test('a real drawing token is an excluded insertion hit while its trailing text boundary remains editable', () => {
  const state = fixture('')
  setDocumentChartAtom(state.paragraph.runs[0], 'chart-menu-drawing')
  state.model.charts = normalizeDocumentCharts([{ id: 'chart-menu-drawing', type: 'column', revision: 0,
    data: { fields: ['Category', 'Value'], records: [['A', 12]] }, geometry: drawingAffineFromFrame({ left: 0, top: 0, width: 480, height: 320 }),
    placement: { wrappingStyle: 'inline', anchor: { paragraphId: state.paragraph.id, runId: state.paragraph.runs[0].id } },
    legend: { visible: true, position: 'bottom' }, categoryField: 0, valueFields: [1], xAxis: { scaleType: 'linear' }, yAxis: { scaleType: 'linear' } }], state.model)
  assert.equal(runText(state.paragraph.runs), '\uFFFC'); assert.equal(state.state().disabled, true)
  state.selection.anchor = state.selection.focus = { blockId: state.paragraph.id, offset: 1 }
  assert.equal(state.state().disabled, false)
})

test('UTF-16 ranges keep physical table tokens and never treat a flat text offset as a public index', () => {
  const state = fixture('A😀B'), table = createTable(1, 1)
  state.model.blocks.unshift({ ...createParagraph(), id: 'chart-menu-prefix-table', type: 'table', runs: [], metadata: { table } })
  state.selection.anchor = state.selection.focus = { blockId: state.paragraph.id, offset: 3 }
  const index = documentPublicBodyIndex(state.model), range = documentChartUiRangeAtSelection(state.model, state.selection, index),
    target = resolveDocumentChartUiTarget(state.model, 'insert', { insertRange: range })
  assert.ok(range.startOffset > 3); assert.equal(target.selection.focus.offset, 3); assert.equal(target.selection.focus.blockId, state.paragraph.id)
  assert.equal(documentChartUiRangeAtSelection(state.model, { anchor: { blockId: state.paragraph.id, offset: 9 }, focus: { blockId: state.paragraph.id, offset: 9 } }), undefined)
})
