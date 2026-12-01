import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook, defaultCellStyle } from '../src/domain/model.ts'
import { createWorksheetCopyName, planWorksheetCopy, remapWorksheetCopyFormula, worksheetCopyEmbeddingIds } from '../src/features/sheet-workbench/sheet-worksheet-copy.ts'
import { copyWorksheetCommandInput } from '../src/api/sheet-lifecycle-commands.ts'
import { FEmbedHostSurface } from '../src/domain/office-embed.ts'
import { OFFICE_EMBEDDED_SHEET_DRAWING, OFFICE_EMBEDDED_SHEET_TAB } from '../src/domain/office-embedded-anchor.ts'
import { readOfficeEmbedResource, writeOfficeEmbedResource } from '../src/features/embedding/office-embed-model.ts'
import { assertSheetShapeRelations, createSheetShape } from '../src/features/sheet-shapes/sheet-shape-authoring.ts'
import { resolveSheetShapeConnectorRoute } from '../src/features/sheet-shapes/sheet-shape-connectors.ts'
import { createSheetSmartArtFromLayout, SHEET_SMART_ART_CATALOG } from '../src/features/sheet-shapes/sheet-smart-art-catalog.ts'
import { sheetShapeWorkbook } from './fixtures/sheet-shape-model-fixture.js'

function fixture() {
  const workbook = createBlankWorkbook()
  workbook.id = 'copy-unit'
  const source = workbook.sheets[0]
  source.id = 'source'; source.name = '数据'; workbook.activeSheetId = source.id
  source.rowCount = 1_048_576; source.columnCount = 16_384
  source.rowHiddenSpans = [{ start: 50, end: 1_048_575, value: true }]
  source.columnWidthSpans = [{ start: 10, end: 16_383, value: 100 }]
  source.cells = {
    '0:0': { id: '0:0', row: 0, col: 0, value: 7, formula: null, display: '7', style: defaultCellStyle(), metadata: { unknown: { keep: true } } },
    '1:0': { id: '1:0', row: 1, col: 0, value: 7, formula: "=SUM('数据'!$A$1,Sales[金额])", display: '7', style: defaultCellStyle() },
    '10:0': { id: '10:0', row: 10, col: 0, value: 7, formula: null, display: '7', style: defaultCellStyle(), metadata: { pivotTableId: 'pivot', pivotGenerated: true } },
  }
  workbook.sheets.push({ ...structuredClone(source), id: 'other', name: '其他', cells: {} })
  workbook.tables = [{ id: 'table', name: 'Sales', sheetId: 'source', range: { startRow: 0, startCol: 0, endRow: 1, endCol: 0 },
    columns: [{ id: 'column', name: '金额' }], showHeaderRow: true, showTotalsRow: false, styleName: 'TableStyleMedium2',
    autoFilter: { range: { startRow: 0, startCol: 0, endRow: 1, endCol: 0 }, columns: { 0: { kind: 'values', selectedItems: [7] } }, filteredRows: [] } }]
  workbook.pivotTables = [{ id: 'pivot', source: { unitId: workbook.id, subUnitId: 'source', sheetName: '数据', range: { startRow: 0, startCol: 0, endRow: 1, endCol: 0 } },
    anchor: { unitId: workbook.id, subUnitId: 'source', row: 10, col: 0 }, fields: [{ id: 'amount', sourceColumn: 0, name: '金额', area: 'value', position: 0, aggregation: 'sum' }],
    options: { repeatRowLabels: false, showRowGrandTotal: true, showColGrandTotal: true, showRowSubtotals: true, showColSubtotals: true, valuePosition: 'column' },
    outputRange: { startRow: 10, startCol: 0, endRow: 10, endCol: 0 }, generatedCellKeys: ['10:0'],
    drillDownMap: { '10:0': { valueFieldId: 'amount', fieldFilters: { amount: 7 } } }, revision: 3 }]
  workbook.charts = [{ id: 'chart', sheetId: 'source', type: 'bar', source: { sheetId: 'source', range: workbook.pivotTables[0].outputRange },
    pivotTableId: 'pivot', position: { x: 100, y: 200 }, size: { width: 320, height: 200 }, revision: 2 }]
  workbook.slicers = [{ id: 'slicer', unitId: workbook.id, hostSheetId: 'source', tableId: 'table', sourceFieldId: 'column', type: 'slicer', caption: '金额',
    position: { row: 20, column: 2 }, size: { rows: 4, columns: 3 }, selectedItems: ['7'], revision: 2 }]
  workbook.metadata = { definedNames: [{ name: 'Local', sheetId: 'source', refersTo: "='数据'!$A$1" },
    { name: 'Other', localSheetId: 1, refersTo: "='其他'!$A$1" }, { name: 'Global', refersTo: "='数据'!$A$1" }], unknown: { keep: true } }
  return workbook
}

test('worksheet copy keeps sparse axes and complete resources with independent identities and remapped bindings', () => {
  const source = fixture(), before = structuredClone(source)
  const plan = planWorksheetCopy(source, 'source', { userId: 'owner', targetSheetId: 'copy' })
  const next = plan.workbook, sheet = next.sheets[1]
  assert.deepEqual(source, before)
  assert.equal(sheet.id, 'copy'); assert.equal(sheet.name, '数据 (2)'); assert.equal(next.activeSheetId, 'copy')
  assert.deepEqual(sheet.rowHiddenSpans, source.sheets[0].rowHiddenSpans)
  assert.equal(sheet.rowCount, 1_048_576)
  assert.deepEqual(Object.keys(sheet.cells).filter(key => !sheet.cells[key].metadata?.pivotGenerated).sort(), Object.keys(source.sheets[0].cells).filter(key => !source.sheets[0].cells[key].metadata?.pivotGenerated).sort())
  assert.equal(Object.values(sheet.cells).filter(cell => cell.metadata?.pivotGenerated).length, 2)
  assert.deepEqual(plan.resources, { tables: 1, pivotTables: 1, charts: 1, slicers: 1 })
  const table = next.tables[1], pivot = next.pivotTables[1], chart = next.charts[1], slicer = next.slicers[1]
  assert.notEqual(table.id, 'table'); assert.notEqual(table.columns[0].id, 'column'); assert.equal(table.name, 'Sales_2')
  assert.equal(sheet.cells['1:0'].formula, "=SUM('数据 (2)'!$A$1,Sales_2[金额])")
  assert.notEqual(pivot.id, 'pivot'); assert.equal(pivot.source.subUnitId, 'copy'); assert.equal(pivot.anchor.subUnitId, 'copy')
  assert.equal(pivot.drillDownMap['1:0'].valueFieldId, pivot.fields[0].id)
  assert.equal(sheet.cells['10:0'].metadata.pivotTableId, pivot.id)
  assert.equal(chart.pivotTableId, pivot.id); assert.equal(chart.source.sheetId, 'copy'); assert.deepEqual(chart.position, { x: 100, y: 200 })
  assert.equal(slicer.tableId, table.id); assert.equal(slicer.sourceFieldId, table.columns[0].id)
  assert.equal(slicer.hostSheetId, 'copy'); assert.deepEqual(slicer.selectedItems, ['7'])
  sheet.cells['0:0'].metadata.unknown.keep = false
  assert.equal(source.sheets[0].cells['0:0'].metadata.unknown.keep, true)
  assert.equal(next.metadata.definedNames.find(entry => entry.sheetId === 'copy').refersTo, "='数据 (2)'!$A$1")
  assert.equal(next.metadata.definedNames.find(entry => entry.name === 'Other').localSheetId, 2)
  assert.equal(next.metadata.definedNames.find(entry => entry.name === 'Global').refersTo, "='数据'!$A$1")
})

test('objects hosted on the copy retain cross-sheet and external data sources', () => {
  const workbook = fixture()
  workbook.pivotTables[0].source = { ...workbook.pivotTables[0].source, subUnitId: 'other', sheetName: '其他' }
  workbook.charts[0].pivotTableId = undefined
  workbook.charts[0].source.sheetId = 'other'
  workbook.slicers[0].hostSheetId = 'other'
  const next = planWorksheetCopy(workbook, 'source', { userId: 'owner' }).workbook
  assert.equal(next.pivotTables[1].source.subUnitId, 'other')
  assert.equal(next.charts[1].source.sheetId, 'other')
  assert.equal(next.slicers.length, 1)
})

test('formula copy preserves text, other-sheet, external, 3D and structured column literals', () => {
  const formula = '=SUM(数据!A1,其他!$B$2,\'[book.xlsx]数据\'!A1,数据:其他!A1,Sales[数据!A1],"数据!A1")'
  assert.equal(remapWorksheetCopyFormula(formula, '数据', '数据 (2)', new Map([['sales', 'Sales_2']])),
    '=SUM(\'数据 (2)\'!A1,其他!$B$2,\'[book.xlsx]数据\'!A1,数据:其他!A1,Sales_2[数据!A1],"数据!A1")')
})

test('copy naming respects case-insensitive collisions and UTF-16 limits', () => {
  const source = '12345678901234567890123456😀xx'
  const name = createWorksheetCopyName([{ id: 's', name: source }], source)
  assert.ok(name.length <= 31); assert.equal(/\ud83d(?!\ude00)/u.test(name), false)
  assert.equal(createWorksheetCopyName([{ id: 's', name: 'Data' }, { id: 'x', name: 'data (2)' }], 'Data'), 'Data (3)')
})

test('private protected source ranges block whole-sheet copy before any candidate becomes observable', () => {
  const workbook = fixture()
  workbook.sheets[0].rangeProtectionRules = [{ id: 'rule', permissionId: 'permission', ownerUserId: 'owner', allowedUserIds: [],
    editState: 'onlyMe', viewState: 'noOneElseCanView', ranges: [{ startRow: 900000, startCol: 15000, endRow: 900001, endCol: 15001 }] }]
  const before = structuredClone(workbook)
  assert.throws(() => planWorksheetCopy(workbook, 'source', { userId: 'visitor' }), /权限/)
  assert.deepEqual(workbook, before)
  const next = planWorksheetCopy(workbook, 'source', { userId: 'owner' }).workbook.sheets[1]
  assert.notEqual(next.rangeProtectionRules[0].permissionId, 'permission')
})

test('copy command accepts fixed subUnitId and rejects conflicting or stale parameter shapes', () => {
  assert.equal(copyWorksheetCommandInput({ unitId: 'u', subUnitId: 's' }).subUnitId, 's')
  for (const input of [null, [], { sheetId: 's', subUnitId: 'x' }, { expectedRevision: -1 }, { expectedHistoryGeneration: 0 }, { host: { unitId: 'u' } }]) {
    assert.throws(() => copyWorksheetCommandInput(input))
  }
})

test('whole-sheet copy reconnects copied connectors to copied owners and preserves endpoint routing', () => {
  const workbook = sheetShapeWorkbook(), before = structuredClone(workbook)
  const next = planWorksheetCopy(workbook, 'data', { userId: 'owner', targetSheetId: 'shape-copy' }).workbook
  const original = workbook.sheets[0].shapes, copied = next.sheets[1].shapes
  const connector = copied[2].shapeData.connector
  assert.equal(connector.start.shapeId, copied[0].id); assert.equal(connector.end.shapeId, copied[1].id)
  assert.notEqual(connector.start.shapeId, original[0].id); assert.notEqual(connector.end.shapeId, original[1].id)
  assert.deepEqual(connector.route, original[2].shapeData.connector.route)
  assert.deepEqual([connector.start.connectionIndex, connector.end.connectionIndex], [0, 2])
  assertSheetShapeRelations(copied)
  const route = resolveSheetShapeConnectorRoute(copied[2], connector, { shapes: copied })
  assert.deepEqual(route, resolveSheetShapeConnectorRoute(original[2], original[2].shapeData.connector, { shapes: original }))
  copied[0].geometry.matrix.e += 50
  assert.notDeepEqual(resolveSheetShapeConnectorRoute(copied[2], connector, { shapes: copied }), route)
  assert.deepEqual(workbook, before)
})

test('whole-sheet copy rejects a dangling connector without publishing the detached sheet', () => {
  const workbook = sheetShapeWorkbook()
  workbook.sheets[0].shapes[2].shapeData.connector.end.shapeId = 'removed-target'
  const before = structuredClone(workbook)
  assert.throws(() => planWorksheetCopy(workbook, 'data', { userId: 'owner' }), /连接线/)
  assert.deepEqual(workbook, before)
})

test('copy remaps shape and SmartArt presentation formulas with table and sheet references in the same transaction', () => {
  const workbook = fixture(), source = workbook.sheets[0]
  const formula = '=SUM(\'数据\'!$A$1,Sales[金额],其他!A1,"数据!A1")'
  const binding = { formula, animationEnabled: true, numberFormat: '0.00', lastValue: 77, lastError: '#REF!' }
  const smartArt = createSheetSmartArtFromLayout(SHEET_SMART_ART_CATALOG[0].id, { idPrefix: 'formula-copy' })
  const presentationId = smartArt.presentationOrder[0]
  assert.ok(presentationId, 'The actual catalog layout supplies a presentation node for the formula fixture.')
  smartArt.presentationShapes[presentationId].data.formulaBinding = structuredClone(binding)
  source.shapes = [createSheetShape(source.id, { id: 'formula-shape', shapeData: { version: 1, formulaBinding: binding } }),
    createSheetShape(source.id, { id: 'formula-smartart', preset: 'smartArt', shapeData: { version: 1, smartArt } })]
  const before = structuredClone(workbook)
  const next = planWorksheetCopy(workbook, source.id, { userId: 'owner', targetSheetId: 'formula-copy' }).workbook
  const copied = next.sheets[1].shapes
  for (const data of [copied[0].shapeData, copied[1].shapeData.smartArt.presentationShapes[presentationId].data]) {
    assert.equal(data.formulaBinding.formula, '=SUM(\'数据 (2)\'!$A$1,Sales_2[金额],其他!A1,"数据!A1")')
    assert.equal(data.formulaBinding.lastValue, undefined); assert.equal(data.formulaBinding.lastError, undefined)
    assert.equal(data.formulaBinding.numberFormat, '0.00'); assert.equal(data.formulaBinding.animationEnabled, true)
  }
  assert.deepEqual(copied[1].shapeData.smartArt.presentationOrder, smartArt.presentationOrder)
  assert.deepEqual(workbook, before)
})

function embeddedWorksheet(surface = FEmbedHostSurface.SheetFloating) {
  const workbook = createBlankWorkbook(); workbook.id = 'embedded-copy-host'
  const sheet = workbook.sheets[0], child = JSON.parse(JSON.stringify(createBlankWorkbook()))
  child.id = 'embedded-child'; child.sheets[0].cells['0:0'] = { id: '0:0', row: 0, col: 0, value: 'pinned', formula: null,
    display: 'pinned', style: defaultCellStyle() }
  const source = { ref: { file: { kind: 'uri', uri: 'fixture://original-author' }, unit: { type: 'sheet', selector: 'original-child' } },
    unitType: 2, creationConfig: { locale: 'zh-CN' } }
  const anchor = { version: 1, embeddingId: 'original-embed', childId: child.id, parentUnitId: workbook.id,
    source, snapshot: { revision: 7, model: child }, interaction: 'readonly', displayTarget: { subUnitId: child.sheets[0].id },
    sourceMeta: { verticalWheelMode: 'host' } }
  const key = surface === FEmbedHostSurface.SheetTab ? OFFICE_EMBEDDED_SHEET_TAB : OFFICE_EMBEDDED_SHEET_DRAWING
  const shape = createSheetShape(sheet.id, { id: 'original-carrier', preset: 'rect', width: 120, height: 80 })
  const owner = surface === FEmbedHostSurface.SheetTab ? sheet : shape
  owner.metadata = { [key]: anchor, officeEmbedHostContext: { subUnitId: sheet.id, runtimeMountMode: 'stage2' }, untouched: { keep: true } }
  if (surface === FEmbedHostSurface.SheetFloating) sheet.shapes = [shape]
  writeOfficeEmbedResource(workbook, { version: 1, embeds: { 'original-embed': { embedId: 'original-embed', hostUnitId: workbook.id,
    hostType: 2, entry: surface, hostAnchorId: owner.id, source, childType: 2, childUnitId: 'runtime-session-child', lifecycle: 'active',
    mode: anchor.interaction, displayTarget: anchor.displayTarget, sourceMeta: anchor.sourceMeta, createdAt: 10, updatedAt: 20 } } })
  return { workbook, sheet, child, owner, key, anchor }
}

test.each([FEmbedHostSurface.SheetFloating, FEmbedHostSurface.SheetTab])('worksheet copy remaps %s carriers and keeps the authored source', surface => {
  const { workbook, sheet, owner, key, anchor } = embeddedWorksheet(surface), before = structuredClone(workbook)
  const next = planWorksheetCopy(workbook, sheet.id, { userId: 'owner', targetSheetId: 'copied-embed-sheet' }).workbook
  assert.deepEqual(worksheetCopyEmbeddingIds(workbook, sheet.id), ['original-embed'])
  const copiedSheet = next.sheets[1], copiedOwner = surface === FEmbedHostSurface.SheetTab ? copiedSheet : copiedSheet.shapes[0]
  const copiedAnchor = copiedOwner.metadata[key], resource = readOfficeEmbedResource(next), descriptor = resource.embeds[copiedAnchor.embeddingId]
  assert.deepEqual(workbook, before)
  assert.notEqual(copiedOwner.id, owner.id); assert.notEqual(copiedAnchor.embeddingId, anchor.embeddingId)
  assert.equal(copiedAnchor.parentUnitId, workbook.id); assert.equal(copiedOwner.metadata.officeEmbedHostContext.subUnitId, copiedSheet.id)
  assert.deepEqual(copiedAnchor.source, anchor.source); assert.deepEqual(copiedAnchor.snapshot, anchor.snapshot)
  assert.deepEqual(copiedAnchor.displayTarget, anchor.displayTarget); assert.equal(copiedAnchor.interaction, 'readonly')
  assert.equal(descriptor.hostAnchorId, copiedOwner.id); assert.equal(descriptor.entry, surface)
  assert.deepEqual(descriptor.source, anchor.source); assert.equal(descriptor.childUnitId, undefined)
  assert.equal(descriptor.createdAt, undefined); assert.equal(descriptor.updatedAt, undefined)
  assert.equal(Object.keys(resource.embeds).length, 2)
  copiedAnchor.snapshot.model.sheets[0].cells['0:0'].value = 'copy-only'
  copiedOwner.metadata.untouched.keep = false
  assert.equal(owner.metadata[key].snapshot.model.sheets[0].cells['0:0'].value, 'pinned')
  assert.equal(owner.metadata.untouched.keep, true)
})

test('worksheet copy detaches a pinned embedding without inventing a service relationship', () => {
  const { workbook, sheet, owner, key } = embeddedWorksheet()
  delete owner.metadata[key].source; delete workbook.metadata.officeEmbedResource
  const next = planWorksheetCopy(workbook, sheet.id, { userId: 'owner' }).workbook
  const anchor = next.sheets[1].shapes[0].metadata[key]
  assert.notEqual(anchor.embeddingId, owner.metadata[key].embeddingId)
  assert.deepEqual(anchor.snapshot, owner.metadata[key].snapshot)
  assert.deepEqual(Object.keys(readOfficeEmbedResource(next).embeds), [])
})

test.each(['server-only', 'soft-deleted', 'wrong-anchor'])('worksheet copy rejects %s embeddings atomically', failure => {
  const { workbook, sheet, owner, key } = embeddedWorksheet()
  if (failure === 'server-only') {
    delete owner.metadata[key].source; delete owner.metadata[key].snapshot; delete workbook.metadata.officeEmbedResource
  } else if (failure === 'soft-deleted') workbook.metadata.officeEmbedResource.embeds['original-embed'].lifecycle = 'soft-deleted'
  else workbook.metadata.officeEmbedResource.embeds['original-embed'].hostAnchorId = 'missing-carrier'
  const before = structuredClone(workbook)
  assert.throws(() => planWorksheetCopy(workbook, sheet.id, { userId: 'owner' }))
  assert.deepEqual(workbook, before)
})

test.each([FEmbedHostSurface.SheetFloating, FEmbedHostSurface.SheetTab])('worksheet copy rejects a %s carrier owned by another parent', surface => {
  const { workbook, sheet, owner, key } = embeddedWorksheet(surface)
  owner.metadata[key].parentUnitId = 'other-parent'
  const before = structuredClone(workbook)
  assert.throws(() => worksheetCopyEmbeddingIds(workbook, sheet.id), /宿主/)
  assert.throws(() => planWorksheetCopy(workbook, sheet.id, { userId: 'owner' }), /宿主/)
  assert.deepEqual(workbook, before)
})

test('worksheet copy rejects duplicate snapshot-only relationships instead of silently merging their capture identities', () => {
  const { workbook, sheet, owner, key } = embeddedWorksheet()
  delete workbook.metadata.officeEmbedResource; delete owner.metadata[key].source
  const second = structuredClone(owner); second.id = 'second-carrier'; sheet.shapes.push(second)
  const before = structuredClone(workbook)
  assert.throws(() => worksheetCopyEmbeddingIds(workbook, sheet.id), /身份/)
  assert.throws(() => planWorksheetCopy(workbook, sheet.id, { userId: 'owner' }), /身份/)
  assert.deepEqual(workbook, before)
})
