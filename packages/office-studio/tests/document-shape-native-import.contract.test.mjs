// Deferred parser contracts. Do not run before unified validation.
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { applyImportedDocumentShapes } from '../src/parser/documentShapes.ts'
import { documentShapePlaceholderIndex } from '../src/features/document/shapes/document-shape-anchors.ts'
import { documentShapeNativeSemantic, rebindDocumentShapeNativeSource, rebindDocumentGroupNativeSource } from '../src/features/document/shapes/document-shape-native-source.ts'

function fixture(shared = false) {
  const model = createBlankDocument(), paragraph = model.blocks[0], matrix = { a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 }
  const author = (id, connector) => ({ id, source: { kind: 'preset', preset: connector ? 'line' : 'rect' }, geometry: { width: 120, height: 80, matrix },
    shapeData: { version: 1, ...(connector ? { connector: { start: { x: 0, y: 0, shapeId: 'a', connectionIndex: 0 }, end: { x: 120, y: 80 }, routing: 'straight' } } : {}) },
    placement: { wrappingStyle: 'inline', anchor: { paragraphId: 'native-pending', runId: `original-${id}` } },
    metadata: { officeShapeSource: { version: 1, baseline: {}, nativeIdToShapeId: { 1: 'a', 2: 'b' } } } })
  paragraph.runs = ['a', 'b'].map(id => ({ ...paragraph.runs[0], id: `original-${id}`, text: '\uFFFC', metadata: { shapeAtom: { version: 1, shapeId: id, runId: `original-${id}` } } }))
  const authors = [author('a', false), author('b', true)], state = { version: 1, revision: 4, groups: [{ id: 'group', frame: { width: 120, height: 80, matrix }, members: [{ kind: 'shape', id: 'a' }, { kind: 'shape', id: 'b' }] }], rootOrder: [{ kind: 'group', id: 'group' }] }
  for (const shape of authors) shape.metadata.officeShapeSource.baseline = documentShapeNativeSemantic(shape, false)
  if (shared) {
    const copy = structuredClone(paragraph); copy.id = 'shared-header-paragraph'
    copy.runs.forEach(run => { run.id = `copied-${run.id}` })
    model.sectionHeaderFooters = { first: { header: '', footer: '', storyContent: { header: { runs: [], paragraphs: [], blocks: [copy] } } } }
  }
  return { model, authors, state }
}
test('native identity hydration rebinds actual atoms, placement and the native replay baseline', () => {
  const { model, authors, state } = fixture(); applyImportedDocumentShapes(model, authors, state)
  assert.equal(model.shapes[0].placement.anchor.paragraphId, model.blocks[0].id)
  assert.equal(model.shapes[0].metadata.officeShapeSource.baseline.placement.anchor.paragraphId, model.blocks[0].id)
  assert.equal(model.shapes[0].metadata.officeShapeSource.baseline.metadata, undefined)
  assert.equal(documentShapePlaceholderIndex(model).size, 2); assert.equal(model.drawingState.groups.length, 1)
})
test('explicitly shared native stories get independent owners, connectors and groups', () => {
  const { model, authors, state } = fixture(true); applyImportedDocumentShapes(model, authors, state)
  const header = model.shapes.filter(shape => shape.placement.host?.kind === 'story'), body = model.shapes.filter(shape => !shape.placement.host)
  assert.equal(model.shapes.length, 4); assert.equal(new Set(model.shapes.map(shape => shape.id)).size, 4)
  assert.equal(header.length, 2); assert.equal(header[1].shapeData.connector.start.shapeId, header[0].id)
  assert.equal(body[1].shapeData.connector.start.shapeId, 'a')
  assert.equal(header[1].metadata.officeShapeSource.nativeIdToShapeId['1'], header[0].id)
  assert.equal(model.drawingState.groups.length, 2); assert.equal(new Set(model.drawingState.groups.map(group => group.id)).size, 2)
  assert.equal(documentShapePlaceholderIndex(model).size, 4)
})
test('linked stories keep one real owner and no second author is manufactured', () => {
  const { model, authors, state } = fixture()
  model.sectionHeaderFooters = { next: { header: '', footer: '', linkToPrevious: true, storyLinkToPrevious: { header: true } } }
  applyImportedDocumentShapes(model, authors, state); assert.equal(model.shapes.length, 2); assert.equal(model.drawingState.groups.length, 1)
})
test('duplicate references within one host and missing native owners fail instead of borrowing another object', () => {
  const duplicate = fixture(); duplicate.model.blocks[0].runs.push(structuredClone(duplicate.model.blocks[0].runs[0]))
  assert.throws(() => applyImportedDocumentShapes(duplicate.model, duplicate.authors, duplicate.state), /重复/)
  const missing = fixture(); missing.model.blocks[0].runs.pop(); assert.throws(() => applyImportedDocumentShapes(missing.model, missing.authors, missing.state), /缺少|目标/)
})
test('an unresolved mixed native graph is preserved as source without a dangling live group', () => {
  const { model, authors, state } = fixture(); state.groups[0].members.push({ kind: 'chart', id: 'unmapped-chart' })
  applyImportedDocumentShapes(model, authors, state)
  assert.equal(model.drawingState.groups.length, 0); assert.deepEqual(model.metadata.retainedImportedDrawingState, state)
  assert.equal(documentShapePlaceholderIndex(model).size, 2)
})
test('identity copying keeps native geometry and paint differences observable to the writer', () => {
  const { authors } = fixture(), shape = structuredClone(authors[0]), before = structuredClone(shape.metadata.officeShapeSource.baseline)
  shape.id = 'copy'; shape.geometry.matrix.e = 400; shape.placement.anchor = { paragraphId: 'new-paragraph', runId: 'new-run' }
  rebindDocumentShapeNativeSource(shape, new Map([['a', 'copy']]))
  assert.equal(shape.metadata.officeShapeSource.baseline.geometry.matrix.e, before.geometry.matrix.e)
  assert.notEqual(shape.metadata.officeShapeSource.baseline.geometry.matrix.e, shape.geometry.matrix.e)
  assert.deepEqual(shape.metadata.officeShapeSource.baseline.placement.anchor, shape.placement.anchor)
})
test('group source identities are copied without authorizing an old native frame over a moved group', () => {
  const { authors, state } = fixture(), group = structuredClone(state.groups[0]), original = structuredClone(group)
  group.metadata = { officeDocumentGroupSource: { version: 1, childIds: { 1: 'a', 2: 'b' }, groupIds: { 9: 'group' },
    baseline: { authors: Object.fromEntries(authors.map(shape => [shape.id, documentShapeNativeSemantic(shape, true)])), groups: { group: original } } } }
  group.id = 'copied-group'; group.frame.matrix.e = 200
  rebindDocumentGroupNativeSource(group, new Map([['a', 'copy-a'], ['b', 'copy-b']]), new Map([['group', 'copied-group']]))
  const source = group.metadata.officeDocumentGroupSource
  assert.equal(source.groupIds['9'], 'copied-group'); assert.equal(source.childIds['1'], 'copy-a')
  assert.equal(source.baseline.groups['copied-group'].members[0].id, 'copy-a')
  assert.equal(source.baseline.groups['copied-group'].frame.matrix.e, 0); assert.equal(group.frame.matrix.e, 200)
  assert.equal(source.baseline.authors['copy-b'].shapeData.connector.start.shapeId, 'copy-a')
})
