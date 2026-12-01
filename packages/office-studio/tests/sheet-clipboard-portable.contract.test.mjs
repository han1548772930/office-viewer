import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook, createBlankSheet, createCell } from '../src/domain/model.ts'
import { captureSheetClipboard, createSheetClipboardPastePlan, applySheetClipboardPastePlan } from '../src/features/sheet-workbench/sheet-clipboard.ts'
import { parsePortableSheetClipboard, serializePortableSheetClipboard } from '../src/features/sheet-workbench/sheet-clipboard-portable.ts'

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

test('portable snapshots retain author runs, null link, raw values, source coordinates and independent ownership', () => {
  const original = capture(), parsed = parsePortableSheetClipboard(serializePortableSheetClipboard(original), original.id)
  assert.deepEqual(parsed, copy(original))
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
  assert.throws(() => decode(nested), /结构预算/)
})
