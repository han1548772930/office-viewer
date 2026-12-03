import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { documentToPublicSnapshot } from '../src/api/document-output.ts'
import { workbookDataToSnapshotJson, snapshotJsonToWorkbookData, documentDataToSnapshotJson, snapshotJsonToDocumentData } from '../src/api/office-snapshot-json.ts'

const encoded = value => btoa(String.fromCharCode(...new TextEncoder().encode(JSON.stringify(value))))
const raw = value => Uint8Array.from(atob(value), character => character.charCodeAt(0))
function workbook() {
  return { id: 'snapshot-book', name: '中文 😀', rev: 4, sheetOrder: ['a', 'empty'], settings: { original: true },
    resources: [{ name: 'PLUGIN', data: '{"author":"中文"}' }], sheets: {
      a: { id: 'a', name: 'Sheet A', rowCount: 2048, columnCount: 20, mergeData: [{ startRow: 0, endRow: 0, startColumn: 0, endColumn: 1 }],
        cellData: { 0: { 0: { v: '001', s: { bg: '#f97316' }, custom: { owner: 'kept' } }, 1: { v: true } },
          513: { 2: { v: 3, f: '=1+2', t: 2 } }, 2047: { 19: { v: null } } } },
      empty: { id: 'empty', name: 'Empty', rowCount: 100, columnCount: 10, cellData: {} } } }
}
test('public workbook JSON blocks preserve sparse rows, styles, formulas, dimensions and resources', () => {
  const source = workbook(), before = structuredClone(source), json = workbookDataToSnapshotJson(source)
  assert.deepEqual(Object.values(json.sheetBlocks).map(block => [block.startRow, block.endRow]), [[0,511],[512,1023],[1536,2047]])
  assert.equal(JSON.parse(new TextDecoder().decode(raw(json.snapshot.workbook.originalMeta))).sheets, undefined)
  assert.deepEqual(snapshotJsonToWorkbookData(json), source); assert.deepEqual(source, before)
  const response = structuredClone(json)
  response.snapshot.workbook.originalMeta = raw(response.snapshot.workbook.originalMeta)
  for (const sheet of Object.values(response.snapshot.workbook.sheets)) sheet.originalMeta = raw(sheet.originalMeta)
  for (const block of Object.values(response.sheetBlocks)) block.data = raw(block.data)
  assert.deepEqual(snapshotJsonToWorkbookData(response), source)
})
test('workbook metadata identities and revision headers must agree', () => {
  const json = workbookDataToSnapshotJson(workbook())
  for (const change of [value => { value.snapshot.unitID = 'another' }, value => { value.snapshot.rev = 5 },
    value => { value.snapshot.workbook.sheets.a.id = 'another' }, value => { value.snapshot.workbook.blockMeta.a.sheetID = 'empty' }]) {
    const value = structuredClone(json); change(value); assert.throws(() => snapshotJsonToWorkbookData(value), /不一致/)
  }
})
test('block ownership, inclusive integer ranges and row/column coordinates are validated before reconstruction', () => {
  const json = workbookDataToSnapshotJson(workbook()), first = Object.keys(json.sheetBlocks)[0]
  for (const change of [value => { value.snapshot.workbook.blockMeta.empty.blocks.push(first) },
    value => { value.sheetBlocks[first].endRow = 2048 }, value => { value.sheetBlocks[first].startRow = 0.5 },
    value => { value.sheetBlocks[first].data = encoded({ 0: { 20: { v: 1 } } }) },
    value => { value.sheetBlocks[first].data = encoded({ '00': { 0: { v: 1 } } }) },
    value => { value.sheetBlocks.stray = { id: 'stray', data: encoded({}) } },
    value => { value.sheetBlocks[first].data = encoded({ 512: { 0: { v: 1 } } }) }]) {
    const value = structuredClone(json); change(value); assert.throws(() => snapshotJsonToWorkbookData(value))
  }
})
test('malformed encoded JSON, nonfinite scalars, class instances and accessor metadata are rejected', () => {
  const json = workbookDataToSnapshotJson(workbook()), first = Object.keys(json.sheetBlocks)[0]
  for (const data of ['not base64!', btoa('\xff'), encoded({ 0: { 0: { v: {} } } }), encoded({ 0: { 0: { f: 10 } } }),
    encoded({ 0: { 0: { s: [] } } })]) assert.throws(() => snapshotJsonToWorkbookData({ ...json, sheetBlocks: { ...json.sheetBlocks, [first]: { ...json.sheetBlocks[first], data } } }))
  const bad = workbook(); bad.sheets.a.cellData[0][0].v = Infinity; assert.throws(() => workbookDataToSnapshotJson(bad))
  const getter = workbook(); Object.defineProperty(getter.settings, 'danger', { enumerable: true, get: () => { throw Error('getter invoked') } })
  assert.throws(() => workbookDataToSnapshotJson(getter), /普通 JSON 对象/)
  const polluted = JSON.parse('{"__proto__":{"x":1}}')
  const badMeta = structuredClone(json); badMeta.snapshot.workbook.originalMeta = encoded(polluted)
  assert.throws(() => snapshotJsonToWorkbookData(badMeta), /普通 JSON 对象/)
})
test('the byte limit applies to all blocks and metadata together, including multibyte text and resources', () => {
  const source = workbook(), json = workbookDataToSnapshotJson(source), payloadBytes = Object.values(json.sheetBlocks).reduce((sum, block) => sum + raw(block.data).length, 0)
  assert.throws(() => workbookDataToSnapshotJson(source, { maxBytes: payloadBytes }), /预算/)
  assert.throws(() => snapshotJsonToWorkbookData(json, { maxBytes: payloadBytes }), /预算/)
  assert.throws(() => workbookDataToSnapshotJson(source, { maxBytes: -1 }), /预算/)
})
test('document modern/traditional flavor, nested public body and styles survive both JSON transport flavors', () => {
  const model = createBlankDocument(); model.id = 'snapshot-doc'; model.blocks[0].runs[0].text = '中文 😀'
  for (const flavor of [1, 2]) {
    model.metadata = { documentFlavor: flavor, documentFlavorContract: 'univer' }
    const source = JSON.parse(JSON.stringify(documentToPublicSnapshot(model, 7))), json = documentDataToSnapshotJson(source)
    assert.deepEqual(snapshotJsonToDocumentData(json), source)
    json.snapshot.doc.originalMeta = raw(json.snapshot.doc.originalMeta)
    assert.deepEqual(snapshotJsonToDocumentData(json), source)
    const invalid = structuredClone(json); invalid.snapshot.doc.originalMeta = encoded({ id: source.id, rev: 7, documentStyle: {}, body: { dataStream: 5 } })
    assert.throws(() => snapshotJsonToDocumentData(invalid), /正文/)
  }
})
