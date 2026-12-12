import assert from 'node:assert/strict'
import { test } from 'vitest'
import { SpreadsheetGeometry } from '../src/rendering/spreadsheet/layout.ts'
import { sheetLinkDestination, sheetLinkRevealAddress, sheetHyperlinkAnchor, sheetRichLinkHits, sheetLinkSelectionAnchor } from '../src/rendering/spreadsheet/hyperlink-anchor.ts'
import { hyperlinkRangeLabel, hyperlinkEditorKind, hyperlinkEditorOptions, hyperlinkRangeTarget } from '../src/features/sheet-workbench/sheet-hyperlink-editor.ts'
import { normalizeSheetHyperlinkTarget, sheetHyperlinkTargetIncludesSelection } from '../src/features/sheet-workbench/sheet-hyperlink.ts'

const viewport = { width: 720, height: 420, scrollLeft: 0, scrollTop: 0, zoom: 1.5 }
const grid = overrides => new SpreadsheetGeometry({ id: 'links', name: 'Links', cells: {}, rowCount: 100, columnCount: 20,
  defaultColumnWidth: 80, defaultRowHeight: 20, freeze: { rows: 1, columns: 1 }, ...overrides })
const anchor = (geometry, view, key) => sheetHyperlinkAnchor(geometry, view, [], { key })

test('independent scroll axes and clipping behind the freeze boundaries', () => {
  const geometry = grid(), x = geometry.headerWidth, y = geometry.headerHeight
  const view = { ...viewport, scrollLeft: 50, scrollTop: 10 }
  assert.deepEqual(anchor(geometry, view, 'A1'), { x, y, width: 120, height: 30 })
  assert.deepEqual(anchor(geometry, view, 'B1'), { x: x + 120, y, width: 70, height: 30 })
  assert.deepEqual(anchor(geometry, view, 'A2'), { x, y: y + 30, width: 120, height: 20 })
  assert.deepEqual(anchor(geometry, view, 'B2'), { x: x + 120, y: y + 30, width: 70, height: 20 })
  assert.equal(anchor(geometry, { ...view, scrollLeft: 120 }, 'B1'), undefined)
  assert.equal(anchor(geometry, { ...view, scrollTop: 30 }, 'A2'), undefined)
  assert.deepEqual(anchor(geometry, { ...view, scrollLeft: 120, scrollTop: 30 }, 'C3'), { x: x + 120, y: y + 30, width: 120, height: 30 })
})

test('nonzero freeze origins, merged owners and cropped viewport edges', () => {
  const geometry = grid({ freeze: { rows: 1, columns: 1, firstRow: 2, firstColumn: 1 }, merges: ['C4:D5'] })
  const x = geometry.headerWidth, y = geometry.headerHeight
  assert.equal(anchor(geometry, viewport, 'A1'), undefined)
  assert.deepEqual(anchor(geometry, viewport, 'B3'), { x, y, width: 120, height: 30 })
  assert.deepEqual(anchor(geometry, viewport, 'D5'), { x: x + 120, y: y + 30, width: 240, height: 60 })
  assert.deepEqual(anchor(geometry, { ...viewport, width: x + 140, height: y + 40 }, 'C4'), { x: x + 120, y: y + 30, width: 20, height: 10 })
  assert.equal(anchor(geometry, viewport, 'Z200'), undefined)
})

const target = 'https://example.test/shared'
const source = { value: 'OneTwo', richText: [{ text: 'One', hyperlink: target, hyperlinkId: 'first' },
  { text: 'T', hyperlink: target, hyperlinkId: 'second' }, { text: 'wo', hyperlink: target, hyperlinkId: 'second', bold: true }] }
const part = (clip, offset, left, top, width = 10) => ({ key: 'C3', x: clip.x + left, y: clip.y + top, width, height: 10,
  offset, cosine: 1, sine: 0, clip })

test('same URL links use distinct ranges, exact fragment edges and the last wrapped line', () => {
  const geometry = grid({ cells: { C3: source } }), rect = anchor(geometry, viewport, 'C3')
  const fragments = [part(rect, 0, 0, 6, 20), part(rect, 3, 20, 6), part(rect, 4, 0, 20, 18)]
  const at = (x, y, allow = true) => sheetRichLinkHits(geometry, viewport, fragments, 'C3', { x: rect.x + x, y: rect.y + y }, () => allow)
  assert.equal(at(19, 6)[0].linkId, 'first')
  assert.equal(at(20, 6)[0].linkId, 'second')
  assert.equal(at(1, 20)[0].offset, 3)
  assert.deepEqual(at(30, 6), [])
  assert.deepEqual(at(1, 20, false), [])
  const span = { start: 3, end: 6, linkId: 'second' }
  assert.deepEqual(sheetHyperlinkAnchor(geometry, viewport, fragments, { key: 'C3', span }),
    { x: rect.x, y: rect.y + 15, width: 18, height: 10 })
  const sameLine = [fragments[1], part(rect, 4, 30, 6, 14)]
  assert.deepEqual(sheetHyperlinkAnchor(geometry, viewport, sameLine, { key: 'C3', span }),
    { x: rect.x + 20, y: rect.y + 1, width: 24, height: 10 })
  const overlap = [...fragments, part(rect, 4, 2, 6)]
  assert.equal(sheetRichLinkHits(geometry, viewport, overlap, 'C3', { x: rect.x + 3, y: rect.y + 6 }, () => true)[0].linkId, 'second')
})

test('rotated cells show all links while direct activation follows only a transformed glyph', () => {
  const geometry = grid({ cells: { C3: { ...source, rotation: 90 } } }), rect = anchor(geometry, viewport, 'C3')
  const fragment = { ...part(rect, 4, 12, 6), sine: 1, cosine: 0 }
  const hit = (x, y, direct) => sheetRichLinkHits(geometry, viewport, [fragment], 'C3', { x: rect.x + x, y: rect.y + y }, () => true, direct)
  assert.deepEqual(hit(40, 12, false).map(item => item.linkId), ['first', 'second'])
  assert.deepEqual(hit(40, 12, true), [])
  assert.equal(hit(12, 10, true)[0].linkId, 'second')
  assert.deepEqual(sheetHyperlinkAnchor(geometry, viewport, [fragment], { key: 'C3', span: { start: 3, end: 6 } }), rect)
})

test('selection retains the last visible line relative to the cell across zoom changes', () => {
  const geometry = grid(), cell = anchor(geometry, viewport, 'C3')
  const lines = [0, 4].map((start, i) => ({ start, end: start + 4, top: cell.y + i * 12, height: 12, xAt: n => cell.x + (n - start) * 6 }))
  const selection = sheetLinkSelectionAnchor({ lines, clip: cell }, 1, 7, cell, viewport.zoom)
  assert.deepEqual(selection, { x: 0, y: 8, width: 12, height: 8 })
  const view = { ...viewport, zoom: 1 }, plain = anchor(geometry, view, 'C3')
  assert.deepEqual(sheetHyperlinkAnchor(geometry, view, [], { key: 'C3', selection }), { x: plain.x, y: plain.y + 8, width: 12, height: 8 })
  assert.equal(sheetLinkSelectionAnchor({ lines, clip: cell }, 2, 2, cell, viewport.zoom), undefined)
})

test('editor options and addresses preserve scope and cross-workbook fragments', () => {
  const workbook = { activeSheetId: 'a', sheets: [{ id: 'a', name: 'One' }, { id: 'b', name: 'Two' }],
    metadata: { definedNames: [{ id: 'total', name: 'Total', refersTo: '=One!A2' }, { name: 'Private', sheetId: 'b', refersTo: '=Two!C1' }] } }
  const options = hyperlinkEditorOptions(workbook, id => id === 'a')
  assert.deepEqual(options.worksheet, [{ label: 'One', value: '#gid=a' }])
  assert.deepEqual(options.definedName, [{ label: 'Total', value: '#rangeid=total' }])
  assert.equal(hyperlinkEditorKind('#gid=a'), 'worksheet')
  assert.equal(hyperlinkEditorKind('#rangeid=total'), 'definedName')
  assert.equal(hyperlinkEditorKind('#gid=a&range=A1&unitid=book'), 'link')
  assert.equal(hyperlinkEditorKind('#gid=a&range=A1'), 'range')
  assert.equal(normalizeSheetHyperlinkTarget(hyperlinkRangeTarget('A1:B2', 'a'), workbook), '#gid=a&range=A1%3AB2')
  assert.equal(normalizeSheetHyperlinkTarget(hyperlinkRangeTarget('Two!C3', 'a'), workbook), '#gid=b&range=C3')
  assert.equal(hyperlinkRangeTarget('', 'a'), '')
})


test('worksheet-only targets activate without fabricating an A1 selection', () => {
  assert.equal(sheetHyperlinkTargetIncludesSelection('#gid=a'), false)
  assert.equal(sheetHyperlinkTargetIncludesSelection('#gid=a&range=B2%3AC4'), true)
  assert.equal(sheetHyperlinkTargetIncludesSelection('#rangeid=name'), true)
  assert.equal(sheetHyperlinkTargetIncludesSelection('#Two!C3'), true)
})

test('worksheet links survive storage and area links rehydrate an editable quoted label', () => {
  const workbook = { id: 'book', activeSheetId: 'a', sheets: [{ id: 'a', name: "O'Brien = 2", rowCount: 100, columnCount: 12 }] }
  const sheets = hyperlinkEditorOptions(workbook, () => true).worksheet
  assert.equal(normalizeSheetHyperlinkTarget('#gid=a', workbook), '#gid=a')
  assert.equal(normalizeSheetHyperlinkTarget('#gid=a&range=', workbook), undefined)
  const uri = '#gid=a&range=B2%3AD6'
  const label = hyperlinkRangeLabel(uri, sheets)
  assert.equal(label, "'O''Brien = 2'!B2:D6")
  assert.equal(normalizeSheetHyperlinkTarget(hyperlinkRangeTarget(label, 'a'), workbook), uri)
  assert.equal(hyperlinkRangeLabel(uri, []), uri)
  assert.equal(sheetHyperlinkTargetIncludesSelection('#Sales'), true)
})

test('navigation checks the full merged selection and chooses the reveal edge for each axis', () => {
  const geometry = grid({ merges: ['C3:D4', 'E4:G6'] })
  const { selection, key, permissionRange } = sheetLinkDestination(geometry, { startRow: 2, endRow: 2, startCol: 3, endCol: 4 })
  assert.equal(key, 'C3')
  assert.deepEqual(selection, { startRow: 2, endRow: 5, startColumn: 2, endColumn: 6 })
  assert.deepEqual(permissionRange, { startRow: 2, endRow: 5, startCol: 2, endCol: 6 })
  assert.equal(sheetLinkRevealAddress(geometry, viewport, selection), 'G6')
  assert.equal(sheetLinkRevealAddress(geometry, { ...viewport, scrollTop: 330 }, selection), 'G3')
  assert.equal(sheetLinkRevealAddress(geometry, { ...viewport, scrollLeft: 960 }, selection), 'C6')
})
