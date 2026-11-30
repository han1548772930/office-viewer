import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { drawingAffineFromFrame } from '../src/domain/drawing-affine.ts'
import { createParagraph, collapsedSelection, normalizeDocument } from '../src/features/document/model/document-model.ts'
import { executeDocumentCommand } from '../src/features/document/commands/document-commands.ts'
import { documentDrawingClipboardData, documentDrawingClipboardPermissions } from '../src/features/document/services/document-drawing-clipboard.ts'
import { readDocumentRichClipboardPayload } from '../src/features/document/services/document-clipboard-payload.ts'
import { documentImageEntries } from '../src/features/document/images/document-image-model.ts'
import { documentChartPlaceholderIndex } from '../src/features/document/charts/document-chart-model.ts'
import { documentShapePlaceholderIndex } from '../src/features/document/shapes/document-shape-anchors.ts'
import { documentToPublicSnapshot } from '../src/api/document-output.ts'
import { documentFromPublicInput } from '../src/api/document-input.ts'
import { shapeFixture, insertShape, openShapes, persistent } from './document-shape-fixture.mjs'

const permission = { documentId: 'shape-contract', userId: 'editor' }
const refs = [{ kind: 'shape', id: 'shape' }, { kind: 'chart', id: 'chart' }, { kind: 'image', id: 'image' }]
const decode = text => text.replace(/&(?:quot|amp|lt|gt|#39);/g, entity => ({ '&quot;': '"', '&amp;': '&', '&lt;': '<', '&gt;': '>', '&#39;': "'" })[entity])
function payload(html) {
  const attribute = name => decode(html.match(new RegExp(name + '="([^"]*)"'))[1])
  const blocks = readDocumentRichClipboardPayload(attribute('data-office-document-content'))
  blocks[0].metadata.documentClipboardDrawings = JSON.parse(attribute('data-office-document-shapes'))
  return blocks
}
function source(group = false) {
  const model = shapeFixture()
  insertShape(model, { shapeData: { version: 1, fill: { kind: 'solid', color: '#FF0000' } }, rotation: 19 })
  model.shapes[0].name = 'Author shape'
  executeDocumentCommand(model, collapsedSelection({ blockId: 'body', offset: 1 }), { id: 'doc.command.insert-chart', chart: {
    id: 'chart', type: 'bar', title: 'Author chart', revision: 0, categoryField: 0, valueFields: [1], legend: { visible: true, position: 'bottom' },
    data: { fields: ['Category', 'Value'], records: [['A', 12], ['B', 24]] },
    geometry: drawingAffineFromFrame({ left: 0, top: 0, width: 240, height: 160 }),
    placement: { wrappingStyle: 'inline', anchor: { paragraphId: 'body', position: 'offset', offset: 1 } },
  } }, permission)
  model.blocks.push({ ...createParagraph(), id: 'image', type: 'image', runs: [], metadata: { image: {
    src: 'data:image/png;base64,AA==', alt: 'Author image', width: 90, height: 60, resourceId: 'picture-resource',
    wrappingStyle: 'inFrontOfText', positionH: { relativeFrom: 0, posOffset: 80 }, positionV: { relativeFrom: 0, posOffset: 120 },
    crop: { top: 0, right: .1, bottom: .05, left: 0 }, flipX: true,
  } } })
  if (group) model.drawingState = { version: 1, revision: 0, rootOrder: [{ kind: 'group', id: 'group' }], groups: [{ id: 'group', members: refs,
    frame: drawingAffineFromFrame({ left: 0, top: 0, width: 360, height: 220 }),
    placement: { wrappingStyle: 'inFrontOfText', anchor: { paragraphId: 'image', runId: 'block:image' },
      positionH: { relativeFrom: 0, posOffset: 80 }, positionV: { relativeFrom: 0, posOffset: 120 } } }] }
  return normalizeDocument(model)
}
function destination() {
  const model = shapeFixture(); model.id = 'clipboard-target'; model.blocks = [{ ...createParagraph('Destination'), id: 'target' }]; return model
}

for (const kind of ['shape', 'chart', 'image']) test(`a ${kind} object carries its editable author and resources into an independent document`, () => {
  const model = source(), before = cloneModel(model), selected = refs.filter(ref => ref.kind === kind)
  const data = documentDrawingClipboardData(model, selected), target = destination()
  executeDocumentCommand(target, collapsedSelection({ blockId: 'target', offset: 0 }), { id: 'doc.command.paste-blocks', blocks: payload(data.html) }, { ...permission, documentId: target.id })
  if (kind === 'shape') { assert.equal(target.shapes.length, 1); assert.notEqual(target.shapes[0].id, 'shape'); assert.deepEqual(target.shapes[0].geometry, model.shapes[0].geometry); assert.equal(target.shapes[0].name, 'Author shape') }
  if (kind === 'chart') { assert.equal(target.charts.length, 1); assert.notEqual(target.charts[0].id, 'chart'); assert.deepEqual(target.charts[0].data, model.charts[0].data); assert.equal(target.charts[0].title, 'Author chart') }
  if (kind === 'image') { const image = documentImageEntries(target)[0]; assert.notEqual(image.imageId, 'image'); assert.deepEqual(image.image, documentImageEntries(model)[0].image) }
  normalizeDocument(target); assert.deepEqual(model, before)
})

test.each([false, true])('mixed drawing paste preserves every author, group and image anchor with isolated history, grouped=%s', (group, context) => {
  const model = source(group), before = cloneModel(model), data = documentDrawingClipboardData(model, group ? [{ kind: 'group', id: 'group' }] : refs)
  const target = destination(), { studio, document } = openShapes(context, target), selection = collapsedSelection({ blockId: 'target', offset: 0 })
  const targetBefore = cloneModel(document.getModel())
  assert.equal(document.executeCommand({ id: 'doc.command.paste-blocks', blocks: payload(data.html) }, selection).changed, true)
  const pasted = cloneModel(document.getModel())
  assert.equal(pasted.shapes.length, 1); assert.equal(pasted.charts.length, 1); assert.equal(documentImageEntries(pasted).length, 1)
  assert.equal(documentShapePlaceholderIndex(pasted).size, 1); assert.equal(documentChartPlaceholderIndex(pasted).size, 1)
  assert.equal(pasted.drawingState?.groups.length ?? 0, group ? 1 : 0)
  if (group) { const current = pasted.drawingState.groups[0]; assert.notEqual(current.id, 'group'); assert.equal(current.members.length, 3); assert.ok(documentImageEntries(pasted).some(entry => entry.inline?.run.id === current.placement.anchor.runId)) }
  assert.equal(studio.editor.history.units[document.id].undo.length, 1)
  document.undo(); assert.deepEqual(persistent(document.getModel()), persistent(targetBefore)); document.redo(); assert.deepEqual(document.getModel().charts[0].data, pasted.charts[0].data)
  const reopened = documentFromPublicInput(documentToPublicSnapshot(document.getModel()), createBlankDocument())
  assert.deepEqual(reopened.charts[0].data, pasted.charts[0].data); assert.deepEqual(reopened.shapes[0].geometry, pasted.shapes[0].geometry)
  assert.equal(reopened.drawingState?.groups.length ?? 0, group ? 1 : 0); assert.deepEqual(model, before)
})

test('whole-group copy permissions include every entity and reject a missing or overlapping selection', () => {
  const model = source(true), group = [{ kind: 'group', id: 'group' }]
  assert.deepEqual(documentDrawingClipboardPermissions(model, group, permission), { copy: true, cut: true })
  model.permissionRules = [{ id: 'no-chart-copy', scope: 'entity', targetId: 'chart', action: 'copy', effect: 'deny', userIds: [] }]
  assert.deepEqual(documentDrawingClipboardPermissions(model, group, permission), { copy: false, cut: false })
  model.permissionRules = [{ id: 'no-shape-edit', scope: 'entity', targetId: 'shape', action: 'edit', effect: 'deny', userIds: [] }]
  assert.deepEqual(documentDrawingClipboardPermissions(model, group, permission), { copy: true, cut: false })
  assert.throws(() => documentDrawingClipboardData(model, [...group, refs[0]]))
  assert.throws(() => documentDrawingClipboardData(model, [{ kind: 'chart', id: 'missing' }]))
})

test('cutting a mixed group removes all authors in one reversible content transaction', context => {
  const { studio, document } = openShapes(context, source(true)), before = cloneModel(document.getModel())
  assert.equal(document.executeCommand({ id: 'doc.command.remove-drawings', selection: [{ kind: 'group', id: 'group' }] }, collapsedSelection({ blockId: 'body', offset: 0 })).changed, true)
  const after = document.getModel(); assert.equal(after.shapes.length, 0); assert.equal(after.charts.length, 0); assert.equal(documentImageEntries(after).length, 0)
  assert.equal(studio.editor.history.units[document.id].undo.length, 1)
  document.undo(); assert.deepEqual(persistent(document.getModel()), persistent(before)); document.redo(); assert.equal(documentImageEntries(document.getModel()).length, 0)
})
