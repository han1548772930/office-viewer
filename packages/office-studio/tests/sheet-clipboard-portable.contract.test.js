import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook, createBlankSheet, createCell } from '../src/domain/model.ts'
import { captureSheetClipboard, createSheetClipboardPastePlan, applySheetClipboardPastePlan } from '../src/features/sheet-workbench/sheet-clipboard.ts'
import { parsePortableSheetClipboard, serializePortableSheetClipboard } from '../src/features/sheet-workbench/sheet-clipboard-portable.ts'
import { FEmbedHostSurface } from '../src/domain/office-embed.ts'
import { OFFICE_EMBEDDED_SHEET_DRAWING } from '../src/domain/office-embedded-anchor.ts'
import { readOfficeEmbedResource, writeOfficeEmbedResource } from '../src/features/embedding/office-embed-model.ts'
import { createSheetShape } from '../src/features/sheet-shapes/sheet-shape-authoring.ts'
import { createSheetDrawingScene } from '../src/features/sheet-drawings/sheet-drawing-host.ts'
import { sheetClipboardRangeBounds } from '../src/features/sheet-workbench/sheet-clipboard-object-geometry.ts'

const copy = value => JSON.parse(JSON.stringify(value))
const sourceRange = { startRow: 3, endRow: 4, startCol: 3, endCol: 4 }
function source() {
  const workbook = createBlankWorkbook()
  workbook.id = 'portable-source'; workbook.calculationMode = 'manual'
  workbook.sheets = [{ ...createBlankSheet('Source'), id: 'portable-source-sheet', rowCount: 80, columnCount: 30 }]
  workbook.activeSheetId = workbook.sheets[0].id
  const rich = createCell(3, 3, '作者<&"\n内容')
  rich.richText = [{ id: 'author-run', text: '作者<&"\n内容', font: { family: 'Arial', bold: true }, vendor: { retained: [1, '字段'] } }]
  rich.metadata = { vendor: { retained: true } }; rich.hyperlink = null
  workbook.sheets[0].cells = { '3:3': rich,
    '3:4': { ...createCell(3, 4, 5), formula: '=D5+$D$5', dataType: 'formula', cachedDataType: 'number' },
    '4:3': createCell(4, 3, 5), '4:4': createCell(4, 4, 9) }
  return workbook
}
function capture(workbook = source(), copyType = 'copy') {
  return captureSheetClipboard(workbook, { unitId: workbook.id, sheetId: workbook.sheets[0].id, range: sourceRange },
    { id: 'portable-copy', copyType, revision: 7, historyGeneration: 4 })
}
const decode = value => parsePortableSheetClipboard(JSON.stringify(value), value.id)

const embeddedRange = { startRow: 0, endRow: 3, startCol: 0, endCol: 2 }
const embeddedTargetRange = { startRow: 10, endRow: 10, startCol: 10, endCol: 10 }
function embeddedSource() {
  const workbook = createBlankWorkbook(); workbook.id = 'embedding-source'
  const sheet = workbook.sheets[0]; sheet.rowCount = 100; sheet.columnCount = 30
  sheet.defaultRowHeight = 30; sheet.defaultColumnWidth = 100
  const child = copy(createBlankWorkbook()); child.id = 'pinned-child'
  child.sheets[0].cells['0:0'] = createCell(0, 0, 'portable author data')
  const source = { ref: { file: { kind: 'self' }, unit: { type: 'sheet', selector: child.id } }, unitType: 2 }
  const shape = createSheetShape(sheet.id, { id: 'embedding-carrier', preset: 'rect', left: 10, top: 10, width: 140, height: 50 })
  shape.metadata = { [OFFICE_EMBEDDED_SHEET_DRAWING]: { version: 1, embeddingId: 'embedding-relation', parentUnitId: workbook.id,
    childId: child.id, source, snapshot: { revision: 4, model: child }, interaction: 'readonly', displayTarget: { subUnitId: child.sheets[0].id } },
    officeEmbedHostContext: { subUnitId: sheet.id, runtimeMountMode: 'stage2' } }
  sheet.shapes = [shape]
  sheet.drawingState = { version: 1, revision: 0, rootOrder: [{ kind: 'shape', id: shape.id }], groups: [] }
  writeOfficeEmbedResource(workbook, { version: 1, embeds: { 'embedding-relation': { embedId: 'embedding-relation', hostUnitId: workbook.id,
    hostType: 2, entry: FEmbedHostSurface.SheetFloating, hostAnchorId: shape.id, source, childType: 2,
    childUnitId: 'runtime-child', lifecycle: 'active', mode: 'readonly', displayTarget: { subUnitId: child.sheets[0].id }, createdAt: 5, updatedAt: 7 } } })
  return { workbook, sheet, shape }
}
function captureEmbedded(workbook, copyType = 'copy') {
  return captureSheetClipboard(workbook, { unitId: workbook.id, sheetId: workbook.sheets[0].id, range: embeddedRange },
    { id: 'embedded-clipboard', copyType, userId: 'local-user' })
}
function embeddedTarget() {
  const workbook = createBlankWorkbook(); workbook.id = 'embedding-destination'
  const sheet = workbook.sheets[0]; sheet.rowCount = 100; sheet.columnCount = 30
  sheet.defaultRowHeight = 20; sheet.defaultColumnWidth = 70
  return workbook
}
function pasteEmbedded(workbook, clipboard, mode = 'all', sheetId = workbook.sheets[0].id) {
  return createSheetClipboardPastePlan(workbook, { unitId: workbook.id, sheetId, range: embeddedTargetRange }, clipboard,
    mode, { userId: 'local-user' })
}

test('portable embeddings preserve pinned author data and source references after the source closes', () => {
  const { workbook, shape } = embeddedSource(), clipboard = captureEmbedded(workbook), target = embeddedTarget()
  const parsed = parsePortableSheetClipboard(serializePortableSheetClipboard(clipboard), clipboard.id)
  assert.equal(parsed.embeddings.length, 1); assert.equal(parsed.embeddings[0].descriptor.childUnitId, undefined)
  const before = structuredClone(target), plan = pasteEmbedded(target, parsed)
  assert.deepEqual(target, before); assert.equal(plan.metadataChanged, true); assert.equal(plan.result.accepted, true)
  applySheetClipboardPastePlan(target, plan)
  const pasted = target.sheets[0].shapes[0], anchor = pasted.metadata[OFFICE_EMBEDDED_SHEET_DRAWING]
  const descriptor = readOfficeEmbedResource(target).embeds[anchor.embeddingId]
  assert.notEqual(pasted.id, shape.id); assert.notEqual(anchor.embeddingId, 'embedding-relation')
  assert.equal(anchor.parentUnitId, target.id); assert.equal(descriptor.hostUnitId, target.id)
  assert.equal(descriptor.hostAnchorId, pasted.id); assert.equal(pasted.metadata.officeEmbedHostContext.subUnitId, target.sheets[0].id)
  assert.deepEqual(descriptor.source, parsed.embeddings[0].descriptor.source)
  assert.equal(descriptor.childUnitId, undefined); assert.equal(descriptor.createdAt, undefined); assert.equal(descriptor.updatedAt, undefined)
  assert.deepEqual(anchor.snapshot, shape.metadata[OFFICE_EMBEDDED_SHEET_DRAWING].snapshot)
  anchor.snapshot.model.sheets[0].cells['0:0'].value = 'destination-only'
  assert.equal(parsed.embeddings[0].shape.metadata[OFFICE_EMBEDDED_SHEET_DRAWING].snapshot.model.sheets[0].cells['0:0'].value, 'portable author data')
  assert.ok(createSheetDrawingScene(target, target.sheets[0].id).objects.some(object => object.ref.id === pasted.id))
})

test('embedded range copies preserve reflection and shear while translating the captured affine origin', () => {
  const { workbook, shape } = embeddedSource()
  shape.geometry = { width: 80, height: 30, matrix: { a: -1, b: .2, c: .3, d: 1, e: 130, f: 20 } }
  const clipboard = decode(captureEmbedded(workbook)), target = embeddedTarget()
  const plan = pasteEmbedded(target, clipboard)
  applySheetClipboardPastePlan(target, plan)
  const result = target.sheets[0].shapes[0].geometry
  const origin = sheetClipboardRangeBounds(target, target.sheets[0], embeddedTargetRange)
  assert.equal(result.width, 80); assert.equal(result.height, 30)
  for (const key of ['a', 'b', 'c', 'd']) assert.ok(Math.abs(result.matrix[key] - shape.geometry.matrix[key]) < 1e-10)
  assert.ok(Math.abs(result.matrix.e - (130 + origin.left - clipboard.sourceOrigin.left)) < 1e-10)
  assert.ok(Math.abs(result.matrix.f - (20 + origin.top - clipboard.sourceOrigin.top)) < 1e-10)
})

test('cut moves an embedding and its drawing ownership while preserving the original relationship identity', () => {
  const { workbook, sheet, shape } = embeddedSource(), clipboard = captureEmbedded(workbook, 'cut')
  const other = { ...createBlankSheet('Other'), id: 'embedded-cut-target', rowCount: 100, columnCount: 30,
    defaultRowHeight: 30, defaultColumnWidth: 100 }
  workbook.sheets.push(other)
  const before = structuredClone(workbook), plan = pasteEmbedded(workbook, clipboard, 'all', other.id)
  assert.deepEqual(workbook, before); assert.equal(plan.result.accepted, true)
  applySheetClipboardPastePlan(workbook, plan)
  const original = workbook.sheets.find(item => item.id === sheet.id), destination = workbook.sheets.find(item => item.id === other.id)
  assert.equal(original.shapes.length, 0); assert.equal(destination.shapes[0].id, shape.id)
  assert.equal(destination.shapes[0].metadata[OFFICE_EMBEDDED_SHEET_DRAWING].embeddingId, 'embedding-relation')
  assert.equal(destination.shapes[0].metadata.officeEmbedHostContext.subUnitId, other.id)
  assert.equal(Object.keys(readOfficeEmbedResource(workbook).embeds).length, 1)
  assert.equal(createSheetDrawingScene(workbook, sheet.id).objects.length, 0)
  assert.equal(createSheetDrawingScene(workbook, other.id).objects[0].ref.id, shape.id)
})

test('cut preserves shape formula referents in both stationary and moved embedded carriers', () => {
  const { workbook, sheet, shape } = embeddedSource(); sheet.name = 'Source'
  shape.shapeData.formulaBinding = { formula: '=A1+D1', lastValue: 100 }
  const stationary = createSheetShape(sheet.id, { id: 'stationary-bound-shape', left: 510, top: 310, width: 40, height: 40,
    shapeData: { version: 1, formulaBinding: { formula: '=Source!A1+Source!D1', lastValue: 200 } } })
  sheet.shapes.push(stationary)
  const other = { ...createBlankSheet('Other'), id: 'formula-move-target', rowCount: 100, columnCount: 30,
    defaultRowHeight: 30, defaultColumnWidth: 100 }
  workbook.sheets.push(other)
  const clipboard = captureEmbedded(workbook, 'cut'), before = structuredClone(workbook)
  const plan = pasteEmbedded(workbook, clipboard, 'all', other.id)
  assert.equal(plan.result.accepted, true); assert.deepEqual(workbook, before)
  applySheetClipboardPastePlan(workbook, plan)
  const stayed = workbook.sheets.find(owner => owner.id === sheet.id).shapes[0]
  const moved = workbook.sheets.find(owner => owner.id === other.id).shapes[0]
  assert.equal(stayed.shapeData.formulaBinding.formula, '=Other!K11+Source!D1')
  assert.equal(moved.shapeData.formulaBinding.formula, '=K11+Source!D1')
  assert.equal(stayed.shapeData.formulaBinding.lastValue, undefined); assert.equal(moved.shapeData.formulaBinding.lastValue, undefined)
})

test('cut refuses a dependent shape formula rewrite in a protected footprint before changing source or target', () => {
  const { workbook, sheet } = embeddedSource(); sheet.name = 'Source'
  sheet.shapes.push(createSheetShape(sheet.id, { id: 'protected-dependent-shape', left: 510, top: 310, width: 40, height: 40,
    shapeData: { version: 1, formulaBinding: { formula: '=Source!A1' } } }))
  sheet.rangeProtectionRules = [{ id: 'protected-dependent', permissionId: 'protected-dependent-permission', ownerUserId: 'other-user',
    allowedUserIds: [], editState: 'onlyMe', viewState: 'everyone', ranges: [{ startRow: 10, endRow: 11, startCol: 5, endCol: 5 }] }]
  const clipboard = captureEmbedded(workbook, 'cut'), before = structuredClone(workbook)
  assert.throws(() => pasteEmbedded(workbook, clipboard), /权限|保护/)
  assert.deepEqual(workbook, before)
})

test.each(['geometry', 'descriptor', 'snapshot'])('cut refuses a stale embedded %s without changing the target', field => {
  const { workbook, shape } = embeddedSource(), clipboard = captureEmbedded(workbook, 'cut')
  if (field === 'geometry') shape.geometry.matrix.e += 1
  else if (field === 'descriptor') workbook.metadata.officeEmbedResource.embeds['embedding-relation'].mode = 'interactive'
  else shape.metadata[OFFICE_EMBEDDED_SHEET_DRAWING].snapshot.model.sheets[0].cells['0:0'].value = 'edited child'
  const before = structuredClone(workbook), plan = pasteEmbedded(workbook, clipboard)
  assert.equal(plan.result.reason, 'stale-source'); assert.deepEqual(workbook, before)
})

test.each(['values', 'formats', 'formulas', 'columnWidths'])('%s paste does not insert an embedded carrier or relationship', mode => {
  const clipboard = captureEmbedded(embeddedSource().workbook), target = embeddedTarget()
  const plan = pasteEmbedded(target, clipboard, mode)
  assert.equal(plan.result.accepted, true); applySheetClipboardPastePlan(target, plan)
  assert.equal(target.sheets[0].shapes?.length ?? 0, 0)
  assert.equal(Object.keys(readOfficeEmbedResource(target).embeds).length, 0)
})

test('range copy excludes partial embeddings and retains completely enclosed absolute embeddings', () => {
  const { workbook, shape } = embeddedSource()
  const partial = captureSheetClipboard(workbook, { unitId: workbook.id, sheetId: workbook.sheets[0].id,
    range: { startRow: 0, endRow: 0, startCol: 0, endCol: 0 } })
  assert.equal(partial.embeddings.length, 0)
  shape.placement = { kind: 'none', left: 10, top: 10, width: 140, height: 50 }
  const before = structuredClone(workbook), copied = captureEmbedded(workbook)
  assert.equal(copied.embeddings.length, 1); assert.equal(copied.embeddings[0].shape.placement.kind, 'none')
  assert.deepEqual(workbook, before)
  const target = embeddedTarget(), plan = pasteEmbedded(target, copied)
  applySheetClipboardPastePlan(target, plan)
  assert.equal(target.sheets[0].shapes[0].placement.kind, 'none')
  assert.notEqual(target.sheets[0].shapes[0].id, shape.id)
})

test('filter gaps exclude an incomplete embedded carrier but a cut keeps its physical rectangle', () => {
  const { workbook, sheet } = embeddedSource()
  sheet.autoFilter = { range: embeddedRange, columns: {}, filteredRows: [1] }
  assert.equal(captureEmbedded(workbook).embeddings.length, 0)
  assert.equal(captureEmbedded(workbook, 'cut').embeddings.length, 1)
})

test('repeated embedding paste allocates independent relationships for every tile', () => {
  const clipboard = captureEmbedded(embeddedSource().workbook), target = embeddedTarget()
  const plan = createSheetClipboardPastePlan(target, { unitId: target.id, sheetId: target.sheets[0].id,
    range: { startRow: 10, endRow: 17, startCol: 10, endCol: 15 } }, clipboard, 'exceptBorders', { userId: 'local-user' })
  assert.equal(plan.result.accepted, true); applySheetClipboardPastePlan(target, plan)
  const shapes = target.sheets[0].shapes, descriptors = readOfficeEmbedResource(target).embeds
  assert.equal(shapes.length, 4); assert.equal(new Set(shapes.map(shape => shape.id)).size, 4)
  assert.equal(Object.keys(descriptors).length, 4)
  for (const shape of shapes) assert.equal(descriptors[shape.metadata[OFFICE_EMBEDDED_SHEET_DRAWING].embeddingId].hostAnchorId, shape.id)
})

test.each(['identity', 'geometry', 'child-type', 'descriptor-anchor', 'lifecycle'])('portable embedding %s corruption rejects before model publication', field => {
  const clipboard = copy(captureEmbedded(embeddedSource().workbook)), entry = clipboard.embeddings[0]
  if (field === 'identity') entry.shape.metadata[OFFICE_EMBEDDED_SHEET_DRAWING].parentUnitId = 'wrong-host'
  else if (field === 'geometry') entry.bounds.width += 1
  else if (field === 'child-type') entry.descriptor.childType = 1
  else if (field === 'lifecycle') entry.descriptor.lifecycle = 'invented'
  else entry.descriptor.hostAnchorId = 'wrong-carrier'
  assert.throws(() => decode(clipboard))
})

test('pasted embedding footprint is protected beyond the written cell rectangle', () => {
  const clipboard = captureEmbedded(embeddedSource().workbook), target = embeddedTarget(), sheet = target.sheets[0]
  sheet.defaultRowHeight = 10; sheet.defaultColumnWidth = 20
  sheet.rangeProtectionRules = [{ id: 'protected-object-tail', permissionId: 'object-tail-permission', ownerUserId: 'other-user',
    allowedUserIds: [], editState: 'onlyMe', viewState: 'everyone', ranges: [{ startRow: 11, endRow: 11, startCol: 16, endCol: 16 }] }]
  const before = structuredClone(target)
  assert.throws(() => pasteEmbedded(target, clipboard), /权限|保护/)
  assert.deepEqual(target, before)
})

test('portable snapshots retain author runs, null link, raw values, source coordinates and independent ownership', () => {
  const original = capture(), parsed = parsePortableSheetClipboard(serializePortableSheetClipboard(original), original.id)
  assert.deepEqual(parsed, { ...copy(original), portable: true })
  assert.deepEqual(parsed.rows, [3, 4]); assert.deepEqual(parsed.columns, [3, 4])
  assert.equal(parsed.cells['0:0'].hyperlink, null)
  parsed.cells['0:0'].richText[0].vendor.retained.push('changed')
  assert.deepEqual(original.cells['0:0'].richText[0].vendor.retained, [1, '字段'])
})

test('a source-free destination uses the common planner to translate formulas and retain author content', () => {
  const clipboard = capture(), serialized = serializePortableSheetClipboard(clipboard)
  const target = source(); target.id = 'portable-target'; target.sheets[0].id = 'portable-target-sheet'
  target.activeSheetId = target.sheets[0].id; target.sheets[0].cells = {}
  const parsed = parsePortableSheetClipboard(serialized, clipboard.id)
  const plan = createSheetClipboardPastePlan(target, { unitId: target.id, sheetId: target.sheets[0].id,
    range: { startRow: 19, endRow: 19, startCol: 11, endCol: 11 } }, parsed, 'all', { userId: 'local-user', region: 'en-US' })
  assert.equal(plan.result.accepted, true); assert.equal(plan.result.changed, true)
  assert.deepEqual(target.sheets[0].cells, {})
  applySheetClipboardPastePlan(target, plan)
  assert.equal(target.sheets[0].cells['19:12'].formula, '=L21+$D$5')
  assert.deepEqual(target.sheets[0].cells['19:11'].richText, clipboard.cells['0:0'].richText)
  assert.deepEqual(target.sheets[0].cells['19:11'].metadata.vendor, clipboard.cells['0:0'].metadata.vendor)
})

test('complete captured table dependencies remain present in portable snapshots', () => {
  const workbook = source()
  workbook.tables = [{ id: 'table-portable', name: 'PortableTable', sheetId: workbook.sheets[0].id, range: sourceRange,
    columns: [{ id: 'a', name: 'First' }, { id: 'b', name: 'Second' }], showHeaderRow: true, showTotalsRow: false,
    styleName: 'TableStyleMedium2', metadata: { vendor: { retained: true } } }]
  const snapshot = capture(workbook), parsed = parsePortableSheetClipboard(serializePortableSheetClipboard(snapshot), snapshot.id)
  assert.equal(parsed.workbookResources.tables.length, 1)
  assert.deepEqual(parsed.workbookResources, copy(snapshot.workbookResources))
  assert.deepEqual(parsed.sourceBounds, snapshot.sourceBounds)
})

test('portable cut state stays explicit and cannot become a foreign destructive move', () => {
  const clipboard = capture(source(), 'cut'), parsed = decode(clipboard), target = source()
  target.id = 'foreign-target'
  assert.equal(parsed.copyType, 'cut')
  const plan = createSheetClipboardPastePlan(target, { unitId: target.id, sheetId: target.sheets[0].id, range: sourceRange }, parsed,
    'all', { userId: 'local-user' })
  assert.equal(plan.result.accepted, false); assert.equal(plan.result.reason, 'cross-workbook-cut')
  assert.deepEqual(target.sheets[0].cells, source().sheets[0].cells)
})

test('portable HTML cannot move live cells even when the actual source IDs and fingerprint match', () => {
  const workbook = source(), clipboard = capture(workbook, 'cut'), before = copy(workbook.sheets[0].cells)
  const plan = createSheetClipboardPastePlan(workbook, { unitId: workbook.id, sheetId: workbook.sheets[0].id,
    range: { startRow: 18, endRow: 18, startCol: 10, endCol: 10 } }, decode(clipboard), 'all', { userId: 'local-user' })
  assert.equal(plan.result.accepted, false); assert.equal(plan.result.reason, 'stale-source')
  assert.deepEqual(workbook.sheets[0].cells, before)
})

test('malformed JSON, mismatching identity and unsupported snapshot version fail before planning', () => {
  const snapshot = capture()
  assert.throws(() => parsePortableSheetClipboard('{', snapshot.id), /无法读取/)
  assert.throws(() => parsePortableSheetClipboard(JSON.stringify(snapshot), 'other'), /不一致/)
  assert.throws(() => parsePortableSheetClipboard(JSON.stringify(snapshot), null), /不一致/)
  assert.throws(() => decode({ ...snapshot, version: 2 }), /快照无效/)
})

test('invalid sparse coordinates, rich runs and resource ownership reject the entire author snapshot', () => {
  const original = copy(capture())
  const coordinates = copy(original); coordinates.cells['0:0'].row = 80
  assert.throws(() => decode(coordinates), /单元格无效/)
  const runs = copy(original); runs.cells['0:0'].richText = [{ text: 42 }]
  assert.throws(() => decode(runs), /富文本运行无效/)
  const resources = copy(original); delete resources.source
  assert.throws(() => decode(resources), /工作簿对象需要内部剪贴板源/)
})

test('non-finite JSON numbers and excessive nesting reject instead of silently changing author metadata', () => {
  const original = capture()
  original.cells['0:0'].metadata.vendor = { invalid: Infinity }
  assert.throws(() => serializePortableSheetClipboard(original), /非有限数值/)
  const serialized = JSON.stringify(capture()).replace('"retained":true', '"retained":1e309')
  assert.throws(() => parsePortableSheetClipboard(serialized, 'portable-copy'), /非有限数值/)
  const nested = capture(); let current = nested.cells['0:0'].metadata
  for (let depth = 0; depth < 140; depth++) { current.nested = {}; current = current.nested }
  assert.throws(() => decode(nested), RangeError)
})
