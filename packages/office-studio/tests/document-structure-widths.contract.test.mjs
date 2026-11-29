// Deferred common-data Canvas/native hydration and actual section geometry drafts.
import assert from 'node:assert/strict'
import { readFileSync } from 'node:fs'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, createTable, runText } from '../src/features/document/model/document-model.ts'
import { documentColumnWidths } from '../src/features/document/layout/document-structural-layout.ts'
import { layoutDocument } from '../src/features/document/layout/document-layout.ts'
import { normalizeDocument } from '../src/parser/documentNormalizer.ts'
import { normalizeDocumentStructures } from '../src/parser/documentStructures.ts'
import { normalizeParsedDocumentSectionGeometry } from '../src/parser/documentSectionGeometry.ts'
import { nativeStackedColumnsFixture, nativeStructureEnvelope, copy } from './fixtures/document-native-structures.mjs'

const cases = JSON.parse(readFileSync(new URL('../../../tests/fixtures/docs/column-layout-cases.json', import.meta.url), 'utf8'))
const paragraph = (id, text = 'x') => ({ ...createParagraph(text), id })
const close = (actual, expected) => assert.ok(Math.abs(actual - expected) < 1e-6, `${actual} != ${expected}`)
const measurer = { measure: text => Array.from(text).length * 7 }
function columns(current, id = current.id) {
  return { ...paragraph(id, ''), type: 'columns', runs: [], columns: { version: 1, gap: current.gap, responsive: current.responsive,
    layout: 'fixed', horizontalPadding: 8, minHeight: 72, columns: current.ratios.map((widthRatio, index) => ({ id: `${id}-c-${index}`, widthRatio,
      minWidth: current.minimums[index], blocks: [paragraph(`${id}-p-${index}`)] })) } }
}

test('the exact same eight fixture cases define Canvas and native column allocation contracts', () => {
  for (const current of cases) {
    const source = columns(current), before = copy(source.columns), result = documentColumnWidths(source.columns, current.available)
    assert.equal(result.stacked, current.stacked); assert.equal(result.gap, current.gap)
    result.widths.forEach((width, index) => close(width, current.widths[index]))
    assert.deepEqual(source.columns, before)
  }
  for (const width of [-1, NaN, Infinity]) assert.throws(() => documentColumnWidths(columns(cases[0]).columns, width), RangeError)
})

test('actual Canvas section and nested cell widths select stack and shrink at their real host', () => {
  for (const responsive of ['stack', 'shrink']) {
    const model = createBlankDocument(); model.page = { width: 700, height: 900, marginTop: 40, marginBottom: 40, marginLeft: 50, marginRight: 50 }
    const first = columns({ id: 'first', ratios: [1, 1], minimums: [180, 180], gap: 20, responsive }), nested = columns({ id: 'nested', ratios: [1, 1], minimums: [130, 130], gap: 20, responsive })
    const table = createTable(1, 1); table.columnWidths = [260]; table.rows[0].cells[0].style.margin = { top: 0, bottom: 0, left: 8, right: 12 }; table.rows[0].cells[0].blocks = [nested]
    model.sectionSetup = { columnCount: 2, columnGap: 20 }
    model.blocks = [first, { ...paragraph('table', ''), type: 'table', runs: [], metadata: { table } }]
    const layout = layoutDocument(model, measurer), root = layout.containers.find(value => value.blockId === 'first'), child = layout.containers.find(value => value.blockId === 'nested')
    close(root.width, 290); close(child.width, 240)
    assert.equal(root.columnGroup.stacked, responsive === 'stack'); assert.equal(child.columnGroup.stacked, responsive === 'stack')
    if (responsive === 'shrink') { assert.deepEqual(root.columnGroup.widths, [180, 180]); assert.deepEqual(child.columnGroup.widths, [130, 130]) }
  }
})

test('stacked native rows hydrate into distinct current columns and preserve current children and host width provenance', () => {
  const { model, table, control } = nativeStackedColumnsFixture(200), left = table.rows[0].cells[0].blocks[0], right = table.rows[1].cells[0].blocks[0]
  right.runs[0].text = 'Current Word right column 😀'
  const source = copy(control.metadata.officeStructure), report = normalizeDocumentStructures(model)
  assert.equal(report.restored.length, 1); const group = model.blocks[0]
  assert.equal(group.type, 'columns'); assert.equal(group.columns.columns[0].blocks[0], left); assert.equal(group.columns.columns[1].blocks[0], right)
  assert.equal(runText(group.columns.columns[1].blocks[0].runs), 'Current Word right column 😀')
  assert.equal(group.metadata.officeStructureNative.hostWidth, 200); assert.equal(group.metadata.officeStructureNative.table.rows[1].cells[0].blocks, undefined)
  assert.deepEqual(control.metadata.officeStructure, source); assert.equal(group.columns.responsive, 'stack')
})

test('stacked native row edits that no longer have a unique author mapping retain all current content', () => {
  for (const mutate of [fixture => fixture.table.rows.push(copy(fixture.table.rows[1])), fixture => fixture.table.rows[0].cells[0].colSpan = 2,
    fixture => fixture.model.contentControls.push({ id: 'row-owner', type: 'richText', placement: 'row', blockId: fixture.groups[0][0].id, startOffset: 0, endOffset: 4,
      tableRowRange: { tableId: fixture.proxy.id, rowIds: [fixture.table.rows[0].id] } })]) {
    const fixture = nativeStackedColumnsFixture(); mutate(fixture); const before = copy(fixture.model.blocks)
    const report = normalizeDocumentStructures(fixture.model); assert.equal(report.restored.length, 0); assert.deepEqual(fixture.model.blocks, before)
  }
})

test('native section geometry DTO normalization drives actual page section and Canvas width after reopen', () => {
  const { envelope } = nativeStructureEnvelope('columns', { stacked: true, width: 200 })
  envelope.payload.data.sectionLayout = [{ startNodeIndex: 0, headerSections: [], footerSections: [], geometry: { version: 1, width: 300, height: 700,
    marginTop: 20, marginBottom: 20, marginLeft: 50, marginRight: 50, columnCount: 1, columnGap: 18, orientation: 'portrait' } }]
  const before = copy(envelope), model = normalizeDocument(envelope)
  assert.equal(model.blocks[0].type, 'columns'); assert.equal(model.page.width, 300); assert.equal(model.page.marginLeft, 50); assert.equal(model.metadata.geometryStatus, 'native-section-geometry')
  const layout = layoutDocument(model, measurer), container = layout.containers.find(container => container.blockId === model.blocks[0].id)
  close(container.width, 200); assert.equal(container.columnGroup.stacked, true); assert.deepEqual(envelope, before)
})

test('section geometry validation rejects invalid sizes enums and protocol versions before publishing defaults', () => {
  for (const geometry of [{ version: 2 }, { version: 1, width: NaN }, { version: 1, columnCount: 0 }, { version: 1, columnCount: 1.5 },
    { version: 1, orientation: 'sideways' }, { version: 1, columnSeparator: 'guess' }, { version: 1, unsupportedFeatures: [2] }]) {
    assert.throws(() => normalizeParsedDocumentSectionGeometry(geometry))
  }
  assert.deepEqual(normalizeParsedDocumentSectionGeometry({ version: 1, width: 600, marginLeft: 0, marginRight: 0 }), { width: 600, marginLeft: 0, marginRight: 0 })
})
