import assert from 'node:assert/strict'
import { afterEach, beforeEach, test, vi } from 'vitest'
import { Window } from 'happy-dom'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { toExcelCellView, toExcelWorkbookView } from '../src/services/excelViewAdapter.ts'
import { setSheetCellStyleProperties } from '../src/features/sheet-workbench/sheet-style-inheritance.ts'
import { sheetCellTextFont } from '../src/features/sheet-workbench/sheet-cell-text-layout.ts'
import { sheetCellRichTextFontValue } from '../src/features/sheet-workbench/sheet-cell-rich-text-style.ts'
import { layoutSheetCellRichText } from '../src/features/sheet-workbench/sheet-cell-rich-text-layout.ts'
import { layoutSheetCellBody } from '../src/features/sheet-workbench/sheet-cell-body-layout.ts'
import { calculateSheetAxisAutoFit } from '../src/features/sheet-workbench/sheet-auto-fit.ts'
import { captureSheetFormatPainterSource, applySheetFormatPainterCommand } from '../src/features/sheet-workbench/sheet-format-painter.ts'
import { captureSheetClipboard } from '../src/features/sheet-workbench/sheet-clipboard.ts'
import { parseSheetClipboardHtml, sheetClipboardContent } from '../src/features/sheet-workbench/sheet-clipboard-content.ts'
import { createSheetRichTextEditorScene, hitSheetRichTextEditor, sheetRichTextEditorCaret } from '../src/rendering/spreadsheet/rich-text-editor.ts'
import { createSheetCellTextCommands } from '../src/rendering/spreadsheet/cell-text.ts'
import { sheetCellBodyFixture } from './fixtures/sheet-image-fixture.js'

// Drafts use deterministic shaping. Browser/font/IME and native Office acceptance remain separate.
const measure = (text, font) => [...text].length * Number(/([\d.]+)px/.exec(font)[1]) / 2
const bounds = { startRow: 0, endRow: 0, startCol: 0, endCol: 0 }
const rect = { x: 0, y: 0, width: 160, height: 80 }
let dom
beforeEach(() => { dom = new Window(); vi.stubGlobal('DOMParser', dom.DOMParser) })
afterEach(() => { vi.unstubAllGlobals(); dom.happyDOM.abort() })

test('script glyphs retain original point size and scale once at each zoom', () => {
  for (const zoom of [.5, 1, 2]) {
    const normal = sheetCellTextFont({ value: 'x', fontSize: 12 }, zoom)
    const superFont = sheetCellTextFont({ value: 'x', fontSize: 12, fontScript: 'superscript' }, zoom)
    const subFont = sheetCellTextFont({ value: 'x', fontSize: 12, fontScript: 'subscript' }, zoom)
    assert.equal(superFont.originFontSize, normal.originFontSize); assert.equal(subFont.originFontSize, normal.originFontSize)
    assert.ok(Math.abs(superFont.fontSize / normal.fontSize - .6) < 1e-12)
    assert.ok(superFont.baselineShift < 0); assert.ok(subFont.baselineShift > 0)
    assert.ok(superFont.ascent > normal.ascent); assert.ok(superFont.stackedAscent > normal.stackedAscent)
  }
})

test('plain script reuses rich Canvas geometry without authoring a synthetic run', () => {
  const cell = { value: 'x2', rawValue: 'x2', fontScript: 'superscript', fontSize: 12 }, before = structuredClone(cell)
  const layout = layoutSheetCellRichText(cell, cell.value, { width: 160, height: 80, wrap: false, measure })
  assert.equal(layout.lines[0].fragments[0].text, 'x2'); assert.ok(layout.lines[0].fragments[0].baselineShift < 0)
  assert.equal(layout.width, measure('x2', sheetCellTextFont(cell).font))
  assert.deepEqual(cell, before); assert.equal(cell.richText, undefined)
})

test('caret affinity and hit testing use the visible scripted glyph at the same UTF-16 boundary', () => {
  const cell = { value: 'H2O', rawValue: 'H2O', fontSize: 12, richText: [{ text: 'H' },
    { text: '2', font: { script: 'superscript' } }, { text: 'O' }] }
  const scene = createSheetRichTextEditorScene(cell, rect, rect, 1, { start: 1, end: 1 },
    { background: '#fff', color: '#000', accent: '#00f', selectionColor: '#ccd', measure })
  const normal = sheetRichTextEditorCaret(scene, 1, 'upstream'), superCaret = sheetRichTextEditorCaret(scene, 1, 'downstream')
  assert.equal(superCaret.x, normal.x); assert.ok(superCaret.top < normal.top); assert.ok(superCaret.height < normal.height)
  const next = sheetRichTextEditorCaret(scene, 2, 'upstream')
  assert.equal(hitSheetRichTextEditor(scene, next.x - .1, next.top + next.height / 2), 2)
  assert.deepEqual(scene.lines[0].offsets, [0, 1, 2, 3])
})

test('script drawing remains applied to numeric and stacked cells', () => {
  for (const stacked of [false, true]) {
    const cell = { value: '12', rawValue: 12, fontSize: 12, fontScript: 'subscript', rotationVertical: stacked }
    const commands = createSheetCellTextCommands({ cell, presentation: { text: '12' }, rect, clip: rect, zoom: 1, measure })
    const glyphs = commands.filter(command => command.kind === 'text')
    assert.ok(glyphs.length > 0); assert.ok(glyphs.every(command => command.font.includes('9.6px')))
  }
  const cell = { value: 'AB', rawValue: 'AB', fontSize: 12, fontScript: 'superscript' }
  const layout = layoutSheetCellRichText(cell, 'AB', { width: 160, height: 80, wrap: false, stacked: true, measure })
  assert.equal(layout.columns[0].glyphs.length, 2)
  assert.ok(layout.columns[0].glyphs[1].top >= layout.columns[0].glyphs[0].stackedAscent + layout.columns[0].glyphs[0].stackedDescent)
})

test('row and column auto-fit use the same script extents as rich text layout', () => {
  const workbook = createBlankWorkbook(), sheet = workbook.sheets[0], cell = createCell(0, 0, 'AB')
  sheet.cells['0:0'] = cell; setSheetCellStyleProperties(cell, { font: { size: 24, script: 'superscript' } })
  const view = toExcelWorkbookView(workbook).sheets[0], source = view.cells.A1
  const layout = layoutSheetCellRichText(source, 'AB', { width: 1000, height: Infinity, wrap: false, measure })
  const column = calculateSheetAxisAutoFit(view, 'column', 0, { measure }), row = calculateSheetAxisAutoFit(view, 'row', 0, { measure })
  assert.equal(column, Math.ceil(layout.width + 12)); assert.equal(row, Math.ceil(layout.height + 6))
})

test('ordered cell body keeps image placement while scripts alter text metrics', () => {
  const cell = toExcelCellView(sheetCellBodyFixture()), plain = layoutSheetCellBody(cell, { width: 1000, height: Infinity, wrap: false, measure })
  const scripted = { ...cell, richText: cell.richText.map(run => ({ ...run, fontScript: 'superscript' })) }
  const layout = layoutSheetCellBody(scripted, { width: 1000, height: Infinity, wrap: false, measure })
  const images = value => value.fragments.filter(fragment => fragment.kind === 'image')
  assert.deepEqual(images(layout).map(image => [image.image.id, image.width, image.height]),
    images(plain).map(image => [image.image.id, image.width, image.height]))
  assert.ok(layout.width < plain.width)
})

test('HTML superscript/subscript exports semantic tags and reopens at original point size', () => {
  const workbook = createBlankWorkbook(), sheet = workbook.sheets[0]
  workbook.id = 'script-clipboard-book'
  sheet.cells['0:0'] = { ...createCell(0, 0, 'x2y3'), richText: [{ text: 'x', font: { size: 18 } },
    { text: '2', font: { size: 18, script: 'superscript' } }, { text: 'y', font: { size: 18 } },
    { text: '3', font: { size: 18, script: 'subscript' } }] }
  const snapshot = captureSheetClipboard(workbook, { unitId: workbook.id, sheetId: sheet.id, range: bounds }), { plain, html } = sheetClipboardContent(snapshot)
  assert.equal(plain, 'x2y3'); assert.match(html, /<sup\b/); assert.match(html, /<sub\b/)
  const restored = parseSheetClipboardHtml(html).cells['0:0']
  assert.equal(restored.value, 'x2y3')
  const scripted = restored.richText.filter(run => ['superscript', 'subscript'].includes(sheetCellRichTextFontValue(run, 'script')))
  assert.deepEqual(scripted.map(run => [run.text, sheetCellRichTextFontValue(run, 'script'), sheetCellRichTextFontValue(run, 'size')]),
    [['2', 'superscript', 18], ['3', 'subscript', 18]])
})

test('a normal format-painter source clears script on target rich text while keeping its content', () => {
  const workbook = createBlankWorkbook(), sheet = workbook.sheets[0]
  sheet.cells['0:0'] = createCell(0, 0, 'source')
  sheet.cells['1:0'] = { ...createCell(1, 0, '2'), richText: [{ text: '2', font: { script: 'superscript' }, vendor: 7 }] }
  setSheetCellStyleProperties(sheet.cells['1:0'], { font: { script: 'superscript' } })
  const source = captureSheetFormatPainterSource(sheet, bounds)
  const result = applySheetFormatPainterCommand(sheet, source, [{ startRow: 1, endRow: 1, startCol: 0, endCol: 0 }])
  assert.equal(result.changed, true); assert.equal(sheet.cells['1:0'].value, '2')
  assert.equal(sheet.cells['1:0'].style.font.script, undefined); assert.equal(sheet.cells['1:0'].richText[0].font?.script, undefined)
  const normalFont = sheetCellTextFont(toExcelCellView(sheet.cells['1:0']))
  assert.equal(normalFont.baselineShift, 0); assert.equal(normalFont.fontSize, normalFont.originFontSize)
  assert.equal(sheet.cells['1:0'].richText[0].vendor, 7)
})
