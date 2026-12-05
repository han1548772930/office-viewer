import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { mapSparklineReferences } from '../src/features/sparkline/sparkline-references.ts'
import { readSparklineDateAxis } from '../src/features/sparkline/sparkline-date-axis.ts'
import { resolveSparklineSource } from '../src/features/sparkline/sparkline-source.ts'
import { translateFormulaReferenceAreas } from '../src/features/formula/formula-reference-areas.ts'
import { captureSheetClipboard, createSheetClipboardPastePlan, applySheetClipboardPastePlan } from '../src/features/sheet-workbench/sheet-clipboard.ts'
import { EXTERNAL_LINK_PATH_TYPE } from '../src/domain/sheet-external-links.ts'

const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main', XM = 'http://schemas.microsoft.com/office/excel/2006/main'
const native = (data = 'Data!A1:C1', date = 'Data!A2:C2') => ({ type: 'line', color: '#246fce', emptyCells: 'gap', axis: 'individual', sourceRange: data,
  officeSource: { version: 1, resolvedColors: { colorSeries: '#246fce' },
    groupXml: `<x:sparklineGroup xmlns:x="${X14}" xmlns:m="${XM}" xmlns:future="urn:test" dateAxis="1" future:keep="yes"><m:f>${date}</m:f><x:colorSeries theme="4"/><future:extra/></x:sparklineGroup>` } })
const range = (r, c, er = r, ec = c) => ({ startRow: r, endRow: er, startCol: c, endCol: ec })

test('data and dates migrate together while retained native colors and unknown extensions survive', () => {
  const original = native(), before = cloneModel(original)
  const shifted = mapSparklineReferences(original, value => translateFormulaReferenceAreas(value, 3, 2))
  assert.equal(shifted.sourceRange, 'Data!C4:E4')
  assert.equal(readSparklineDateAxis(shifted).source, 'Data!C5:E5')
  assert.match(shifted.officeSource.groupXml, /future:keep="yes"/)
  assert.match(shifted.officeSource.groupXml, /colorSeries theme="4"/)
  assert.match(shifted.officeSource.groupXml, /future:extra/)
  assert.deepEqual(original, before)
  assert.equal(mapSparklineReferences(original, value => value), original)
})

test('ordinary cell copy moves both sparkline sources and preserves absolute date coordinates', () => {
  const book = createBlankWorkbook(); book.id = 'book'; book.sheets[0].name = 'Data'
  const sheet = book.sheets[0], source = native('Data!A1:C1', 'Data!$A$2:C$2')
  sheet.cells['0:4'] = { ...createCell(0, 4, null), sparkline: source }
  const snapshot = captureSheetClipboard(book, { unitId: book.id, sheetId: sheet.id, range: range(0, 4) })
  const plan = createSheetClipboardPastePlan(book, { unitId: book.id, sheetId: sheet.id, range: range(3, 6) }, snapshot, 'all', { userId: 'local-user' })
  assert.equal(plan.result.accepted, true); applySheetClipboardPastePlan(book, plan)
  const pasted = book.sheets[0].cells['3:6'].sparkline
  assert.equal(pasted.sourceRange, 'Data!C4:E4')
  assert.equal(readSparklineDateAxis(pasted).source, 'Data!$A$2:E$2')
  assert.equal(readSparklineDateAxis(source).source, 'Data!$A$2:C$2')
})

test('copying a grouped sparkline does not merge the new members into an existing group of the same id', () => {
  const book = createBlankWorkbook(); book.id = 'groups'; book.sheets[0].name = 'Data'
  const sheet = book.sheets[0]
  for (const col of [4, 5]) sheet.cells[`0:${col}`] = { ...createCell(0, col, null), sparkline: { ...native(), groupId: 'native-group-0' } }
  const snapshot = captureSheetClipboard(book, { unitId: book.id, sheetId: sheet.id, range: range(0, 4, 0, 5) })
  const plan = createSheetClipboardPastePlan(book, { unitId: book.id, sheetId: sheet.id, range: range(3, 4, 4, 5) }, snapshot, 'all', { userId: 'local-user' })
  assert.equal(plan.result.accepted, true); applySheetClipboardPastePlan(book, plan)
  const cells = book.sheets[0].cells
  assert.equal(cells['0:4'].sparkline.groupId, 'native-group-0')
  assert.equal(cells['3:4'].sparkline.groupId, cells['3:5'].sparkline.groupId)
  assert.equal(cells['4:4'].sparkline.groupId, cells['4:5'].sparkline.groupId)
  assert.notEqual(cells['3:4'].sparkline.groupId, cells['0:4'].sparkline.groupId)
  assert.notEqual(cells['3:4'].sparkline.groupId, cells['4:4'].sparkline.groupId)
})

test('external numeric slots resolve through their owning catalog and never through a coincidental unit id', () => {
  const owner = createBlankWorkbook(), remote = createBlankWorkbook(); remote.id = 'remote'; remote.sheets[0].name = 'Source'
  const link = { relationshipId: 'rId1', relationships: [{ id: 'rId1', kind: EXTERNAL_LINK_PATH_TYPE, target: '../Source%20Book.xlsx' }], sheetNames: ['Source'], definedNames: [], sheets: [] }
  const remoteScope = { unitId: 'remote', aliases: ['Source Book.xlsx'], sheets: remote.sheets }
  const misleading = { unitId: '1', sheets: [{ id: 'wrong', name: 'Source' }] }
  const scope = { sheets: owner.sheets, formulaWorkbook: owner, externalWorkbooks: [remoteScope, misleading] }
  assert.equal(resolveSparklineSource("'[1]Source'!A1:C1", owner.sheets[0], scope).status, 'unresolved')
  owner.externalLinks = { links: [link] }
  const result = resolveSparklineSource("'[1]Source'!A1:C1", owner.sheets[0], scope)
  assert.equal(result.status, 'resolved'); assert.equal(result.sheet.id, remote.sheets[0].id)
  assert.equal(result.areas[0].unitId, 'remote')
  scope.externalWorkbooks.push({ ...remoteScope, unitId: 'duplicate' })
  assert.equal(resolveSparklineSource("'[1]Source'!A1:C1", owner.sheets[0], scope).status, 'unresolved')
})
