import { describe, test } from 'vitest'
import assert from 'node:assert/strict'
import { layoutSheetCellRichText } from '../src/features/sheet-workbench/sheet-cell-rich-text-layout.ts'
import { layoutSheetStackedText } from '../src/features/sheet-workbench/sheet-cell-text-layout.ts'
import { calculateSheetAxisAutoFit } from '../src/features/sheet-workbench/sheet-auto-fit.ts'
import { createSheetCellTextCommands } from '../src/rendering/spreadsheet/cell-text.ts'
import { createSheetRichTextEditorScene, hitSheetRichTextEditor, hitSheetRichTextEditorPosition, moveSheetRichTextEditorCaret, sheetRichTextEditorCaret } from '../src/rendering/spreadsheet/rich-text-editor.ts'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { toExcelCellView, toExcelWorkbookView } from '../src/services/excelViewAdapter.ts'
import { sheetCellFontValues, sheetCellRichTextRunView, setSheetCellRichTextFont } from '../src/features/sheet-workbench/sheet-cell-rich-text-style.ts'
import { applySheetFontFormatCommand, applySheetViewFontFormatCommand } from '../src/features/sheet-workbench/sheet-font-format-command.ts'
import { clampSheetRichTextEditorScroll, stepSheetRichTextEditorDragScroll } from '../src/rendering/spreadsheet/rich-text-editor-scroll.ts'

describe('cell rich text rendering', () => {
  // Draft only. Deterministic measurements verify geometry contracts, not browser font shaping.
  const size = font => Number(/([\d.]+)px/u.exec(font)[1])
  const measure = (text, font) => [...text].length * size(font) / 2
  const rect = { x: 0, y: 0, width: 160, height: 90 }
  const appearance = { background: '#ffffff', color: '#ddeeff', accent: '#112233', selectionColor: '#ccddff', measure }
  const mixed = () => ({ value: 'aa\nbb', rawValue: 'aa\nbb', fontSize: 11, vertical: 'top',
    richText: [{ text: 'aa\n', font: { family: 'Arial', size: 9 } }, { text: 'bb', font: { family: 'Georgia', size: 18 }, color: '#ff0000' }] })

  test('mixed font lines use actual run widths, variable heights and original UTF-16 paragraph offsets', () => {
    const cell = mixed(), layout = layoutSheetCellRichText(cell, cell.value, { width: 150, height: Infinity, wrap: false, measure })
    assert.deepEqual(layout.lines.map(line => [line.start, line.end]), [[0, 2], [3, 5]])
    assert.deepEqual(layout.lines.map(line => line.width), [12, 24])
    assert.ok(Math.abs(layout.lines[0].lineHeight - 14.4) < 1e-8)
    assert.ok(Math.abs(layout.lines[1].top - 14.4) < 1e-8)
    assert.ok(Math.abs(layout.height - 43.2) < 1e-8)
  })

  test('identical text with different run fonts breaks by source ranges instead of a string lookup', () => {
    const cell = { value: 'ab ab', rawValue: 'ab ab', richText: [{ text: 'ab ', fontSize: 9 }, { text: 'ab', fontSize: 18 }] }
    const layout = layoutSheetCellRichText(cell, cell.value, { width: 25, height: Infinity, wrap: true, measure })
    assert.deepEqual(layout.lines.map(line => [line.text, line.start, line.end]), [['ab ', 0, 3], ['ab', 3, 5]])
    assert.deepEqual(layout.lines.map(line => line.width), [18, 24])
  })

  test('an imported run boundary inside a grapheme uses its leading character font without drawing split marks', () => {
    const cell = { value: 'e\u0301x', rawValue: 'e\u0301x', richText: [{ text: 'e', fontSize: 9 }, { text: '\u0301x', fontSize: 24 }] }
    const layout = layoutSheetCellRichText(cell, cell.value, { width: 200, height: Infinity, wrap: false, measure })
    assert.deepEqual(layout.lines[0].fragments.map(fragment => [fragment.text, fragment.start, fragment.end, fragment.fontSize]),
      [['e\u0301', 0, 2, 12], ['x', 2, 3, 32]])
  })

  test('backend-neutral text commands retain individual fonts, colors and hyperlink decorations', () => {
    const cell = { value: 'abcd', rawValue: 'abcd', fontSize: 11, color: '#556677',
      richText: [{ text: 'ab', fontFamily: 'Arial', fontSize: 9, strike: true },
        { text: 'cd', font: { family: 'Georgia', size: 18 }, hyperlink: 'https://example.test' }] }
    const commands = createSheetCellTextCommands({ cell, presentation: { text: cell.value }, rect, clip: rect, zoom: 1, measure })
    const text = commands.filter(command => command.kind === 'text')
    assert.deepEqual(text.map(command => [command.text, command.color, size(command.font)]), [['ab', '#556677', 12], ['cd', '#0563c1', 24]])
    assert.match(text[0].font, /Arial/u); assert.match(text[1].font, /Georgia/u)
    assert.equal(commands.filter(command => command.kind === 'line').length, 2)
  })

  test('rotation and shrink-to-fit scale all run fonts together and preserve their relative sizes', () => {
    const cell = { ...mixed(), value: 'aabb', rawValue: 'aabb', rotation: 45, shrinkToFit: true,
      richText: [{ text: 'aa', fontSize: 9 }, { text: 'bb', fontSize: 18 }] }
    const commands = createSheetCellTextCommands({ cell, presentation: { text: cell.value }, rect: { ...rect, width: 40 }, clip: rect, zoom: 1, measure })
    const text = commands.filter(command => command.kind === 'text')
    assert.equal(text.length, 2); assert.ok(text.every(command => command.rotation === 45))
    assert.ok(size(text[1].font) < 24); assert.ok(Math.abs(size(text[1].font) / size(text[0].font) - 2) < 1e-8)
  })

  test('stacked rich text uses each glyph font height and rejects nonfinite optional glyph measurements', () => {
    const cell = { value: 'ab', rawValue: 'ab', richText: [{ text: 'a', fontSize: 9 }, { text: 'b', fontSize: 18 }] }
    const layout = layoutSheetCellRichText(cell, cell.value, { width: 100, height: Infinity, wrap: false, stacked: true, measure })
    assert.equal(layout.columns[0].height, 36); assert.deepEqual(layout.columns[0].glyphs.map(glyph => glyph.top), [0, 12])
    const invalid = layoutSheetStackedText('ab', { height: 20, lineHeight: 10, wrap: true, measure: text => text.length * 5,
      glyphHeight: start => start === 0 ? NaN : Infinity })
    assert.equal(invalid.columns[0].height, 20); assert.equal(invalid.height, 20)
  })

  test('auto-fit derives dimensions from the same rich text layout and formula/number displays keep their separate path', () => {
    const cell = mixed(), sheet = { id: 'sheet', name: 'Sheet', cells: { A1: cell }, rowCount: 10, columnCount: 5, defaultColumnWidth: 160, defaultRowHeight: 26 }
    const layout = layoutSheetCellRichText(cell, cell.value, { width: 148, height: Infinity, wrap: false, measure })
    assert.equal(calculateSheetAxisAutoFit(sheet, 'row', 0, { measure }), Math.ceil(layout.height + 6))
    assert.equal(calculateSheetAxisAutoFit(sheet, 'column', 0, { measure }), Math.ceil(layout.width + 12))
    assert.equal(layoutSheetCellRichText({ ...cell, rawValue: 123, value: '123' }, '123', { width: 100, height: 100, wrap: false, measure }), undefined)
    assert.equal(layoutSheetCellRichText({ ...cell, formula: '=1' }, cell.value, { width: 100, height: 100, wrap: false, measure }), undefined)
  })

  test('justification keeps leading whitespace and source offsets for plain and rich text', () => {
    const value = '  ab cd ef gh ij kl'
    for (const rich of [false, true]) {
      const cell = { value, rawValue: value, align: 'justify', wrapStrategy: 'wrap', fontSize: 11,
        ...(rich ? { richText: [{ text: value, font: { italic: true } }] } : {}) }
      const commands = createSheetCellTextCommands({ cell, presentation: { text: value }, rect: { ...rect, width: 112, height: 300 }, clip: rect, zoom: 1, measure })
      assert.equal(commands.filter(command => command.kind === 'text').map(command => command.text).join(''), value)
    }
  })

  test('rich editor hit geometry respects supplementary characters and the fonts that Canvas actually draws', () => {
    const cell = { value: 'A🙂BC', rawValue: 'A🙂BC', richText: [{ text: 'A', fontSize: 9 }, { text: '🙂BC', fontSize: 18 }] }
    const scene = createSheetRichTextEditorScene(cell, rect, rect, 1, { start: 1, end: 3 }, appearance)
    const line = scene.lines[0]
    assert.deepEqual(line.offsets, [0, 1, 3, 4, 5])
    assert.equal(hitSheetRichTextEditor(scene, line.xAt(1), line.top + 2), 1)
    assert.equal(hitSheetRichTextEditor(scene, line.xAt(3), line.top + 2), 3)
    assert.equal(scene.commands.filter(command => command.kind === 'rect').length, 2)
    assert.equal(sheetRichTextEditorCaret(scene, 5).x, line.xAt(5))
  })

  test('visual line navigation and scroll share variable-height line coordinates', () => {
    const cell = mixed(), scene = createSheetRichTextEditorScene(cell, rect, rect, 1, { start: 1, end: 1 }, { ...appearance, scrollLeft: 2, scrollTop: 4 })
    const down = moveSheetRichTextEditorCaret(scene, 1, 'ArrowDown')
    assert.equal(down.offset, 4); assert.equal(moveSheetRichTextEditorCaret(scene, 4, 'Home').offset, 3)
    assert.equal(moveSheetRichTextEditorCaret(scene, 4, 'End').offset, 5)
    assert.equal(scene.lines[0].top, -1); assert.ok(scene.contentHeight > 43)
  })

  test('editor default colors preserve explicit run colors, justification is disabled while editing and IME uses the native host', () => {
    const cell = { value: 'abcd', rawValue: 'abcd', align: 'justify', richText: [{ text: 'ab' }, { text: 'cd', color: '#ff0000' }] }
    const scene = createSheetRichTextEditorScene(cell, rect, rect, 1, { start: 4, end: 4 }, appearance)
    assert.deepEqual(scene.commands.filter(command => command.kind === 'text').map(command => command.color), ['#ddeeff', '#ff0000'])
    const composing = createSheetRichTextEditorScene(cell, rect, rect, 1, { start: 4, end: 4 }, { ...appearance, composing: true })
    assert.equal(composing.commands.filter(command => command.kind === 'text' || command.kind === 'line').length, 0)
    assert.equal(composing.commands[0].fill, '#ffffff')
  })

  test('hiding the blink caret preserves text commands and hit geometry while retaining the same owned caret command', () => {
    const cell = mixed(), selection = { start: 4, end: 4 }
    const visible = createSheetRichTextEditorScene(cell, rect, rect, 1, selection, appearance)
    const hidden = createSheetRichTextEditorScene(cell, rect, rect, 1, selection, { ...appearance, caretVisible: false })
    assert.ok(visible.caret && hidden.caret)
    assert.ok(visible.commands.includes(visible.caret)); assert.equal(hidden.commands.includes(hidden.caret), false)
    assert.deepEqual(visible.commands.filter(command => command !== visible.caret), hidden.commands)
    const geometry = value => value.lines.map(line => [line.start, line.end, line.top, line.height, line.offsets,
      line.offsets.map(offset => line.xAt(offset))])
    assert.deepEqual(geometry(visible), geometry(hidden))
    assert.deepEqual(sheetRichTextEditorCaret(visible, 4), sheetRichTextEditorCaret(hidden, 4))
    assert.equal(hitSheetRichTextEditor(visible, 10, 20), hitSheetRichTextEditor(hidden, 10, 20))
  })

  test('blur, noncollapsed selection and composition suppress the caret without suppressing their logical selection coordinates', () => {
    const cell = mixed()
    for (const [selection, state] of [[{ start: 2, end: 2 }, { focused: false }], [{ start: 1, end: 4 }, {}],
      [{ start: 2, end: 2 }, { composing: true }]]) {
      const scene = createSheetRichTextEditorScene(cell, rect, rect, 1, selection, { ...appearance, ...state })
      assert.equal(scene.caret, undefined)
      assert.ok(scene.lines.length > 0 && sheetRichTextEditorCaret(scene, selection.end))
    }
  })

  test('long editor scene construction does not shape every growing character prefix eagerly', () => {
    const value = 'a'.repeat(12_000), cell = { value, rawValue: value, richText: [{ text: value, fontSize: 11 }] }
    let measuredCharacters = 0
    const scene = createSheetRichTextEditorScene(cell, rect, rect, 1, { start: 0, end: 0 }, { ...appearance,
      measure: (text, font) => { measuredCharacters += text.length; return measure(text, font) } })
    assert.ok(measuredCharacters < value.length * 8)
    assert.equal(scene.lines[0].offsets.length, value.length + 1)
    assert.ok(hitSheetRichTextEditor(scene, 40, 5) > 0)
  })

  test('a selection starting on a shared wrap offset paints only the following visual row', () => {
    const cell = { value: 'abcd', rawValue: 'abcd', wrapStrategy: 'wrap', richText: [{ text: 'abcd', fontSize: 9 }] }
    const area = { ...rect, width: 24 }
    for (const selection of [{ start: 2, end: 3 }, { start: 3, end: 2 }]) {
      const scene = createSheetRichTextEditorScene(cell, area, area, 1, selection, appearance)
      const marks = scene.commands.filter(item => item.kind === 'rect' && item.fill === appearance.selectionColor)
      assert.equal(marks.length, 1); assert.equal(marks[0].y, scene.lines[1].top)
    }
  })

  test('CRLF interiors choose the adjacent caret by affinity and keep hard-break selection visible', () => {
    const value = 'A\r\nB\r\nC', cell = { value, rawValue: value, richText: [{ text: value, fontSize: 9 }] }
    const scene = createSheetRichTextEditorScene(cell, rect, rect, 1, { start: 1, end: 3 }, appearance)
    const marks = scene.commands.filter(item => item.kind === 'rect' && item.fill === appearance.selectionColor)
    assert.equal(marks.length, 1); assert.equal(marks[0].x, scene.lines[0].xAt(1))
    assert.equal(sheetRichTextEditorCaret(scene, 2, 'upstream').lineIndex, 0)
    assert.equal(sheetRichTextEditorCaret(scene, 2, 'downstream').lineIndex, 1)
    assert.equal(sheetRichTextEditorCaret(scene, -1).lineIndex, 0)
    assert.equal(sheetRichTextEditorCaret(scene, NaN), undefined)
  })

  test('native offsets inside an emoji do not paint half a cluster or place a caret in a surrogate pair', () => {
    const value = 'A🌿B', cell = { value, rawValue: value, richText: [{ text: value, fontSize: 9 }] }
    const scene = createSheetRichTextEditorScene(cell, rect, rect, 1, { start: 2, end: 3 }, appearance)
    const line = scene.lines[0], mark = scene.commands.find(item => item.kind === 'rect' && item.fill === appearance.selectionColor)
    assert.equal(mark.x, line.xAt(1)); assert.equal(mark.width, line.xAt(3) - line.xAt(1))
    assert.equal(sheetRichTextEditorCaret(scene, 2, 'upstream').x, line.xAt(1))
    assert.equal(sheetRichTextEditorCaret(scene, 2, 'downstream').x, line.xAt(3))
  })

  test('wrapped boundaries keep distinct visual caret rows for one native UTF-16 offset', () => {
    const cell = { value: 'abcd', rawValue: 'abcd', wrapStrategy: 'wrap', richText: [{ text: 'abcd', fontSize: 9 }] }
    const area = { ...rect, width: 24 }, scene = createSheetRichTextEditorScene(cell, area, area, 1, { start: 2, end: 2 }, appearance)
    assert.deepEqual(scene.lines.map(line => [line.start, line.end]), [[0, 2], [2, 4]])
    assert.equal(sheetRichTextEditorCaret(scene, 2, 'upstream').lineIndex, 0)
    assert.equal(sheetRichTextEditorCaret(scene, 2, 'downstream').lineIndex, 1)
    const upstream = createSheetRichTextEditorScene(cell, area, area, 1, { start: 2, end: 2 }, { ...appearance, caretAffinity: 'upstream' })
    const downstream = createSheetRichTextEditorScene(cell, area, area, 1, { start: 2, end: 2 }, { ...appearance, caretAffinity: 'downstream' })
    assert.equal(upstream.commands.filter(command => command.kind === 'line').at(-1).y1, upstream.lines[0].top)
    const caret = downstream.commands.filter(command => command.kind === 'line').at(-1)
    assert.equal(caret.y1, downstream.lines[1].top); assert.equal(caret.pixelSnap, true)
  })

  test('mouse hits at the end and start of adjacent wrapped rows share offsets while retaining their own affinity', () => {
    const cell = { value: 'abcd', rawValue: 'abcd', wrapStrategy: 'wrap', richText: [{ text: 'abcd', fontSize: 9 }] }
    const area = { ...rect, width: 24 }, scene = createSheetRichTextEditorScene(cell, area, area, 1, { start: 0, end: 0 }, appearance)
    const [first, second] = scene.lines
    const end = hitSheetRichTextEditorPosition(scene, first.xAt(first.end) + 100, first.top + first.height / 2)
    const start = hitSheetRichTextEditorPosition(scene, second.xAt(second.start) - 100, second.top + second.height / 2)
    assert.deepEqual(end, { offset: 2, affinity: 'upstream' }); assert.deepEqual(start, { offset: 2, affinity: 'downstream' })
    assert.equal(sheetRichTextEditorCaret(scene, end.offset, end.affinity).lineIndex, 0)
    assert.equal(sheetRichTextEditorCaret(scene, start.offset, start.affinity).lineIndex, 1)
  })

  test('repeated End and subsequent Home stay on the selected visual line and vertical motion preserves its target end', () => {
    const cell = { value: 'abcdef', rawValue: 'abcdef', wrapStrategy: 'wrap', richText: [{ text: 'abcdef', fontSize: 9 }] }
    const area = { ...rect, width: 24 }, scene = createSheetRichTextEditorScene(cell, area, area, 1, { start: 0, end: 0 }, appearance)
    const end = moveSheetRichTextEditorCaret(scene, 0, 'End')
    assert.deepEqual(end, { offset: 2, affinity: 'upstream' })
    const focused = { ...scene, caretAffinity: end.affinity }
    assert.deepEqual(moveSheetRichTextEditorCaret(focused, end.offset, 'End'), end)
    assert.deepEqual(moveSheetRichTextEditorCaret(focused, end.offset, 'Home'), { offset: 0, affinity: 'downstream' })
    const down = moveSheetRichTextEditorCaret(focused, end.offset, 'ArrowDown')
    assert.equal(down.offset, 4); assert.equal(down.affinity, 'upstream')
    assert.equal(sheetRichTextEditorCaret({ ...scene, caretAffinity: down.affinity }, down.offset).lineIndex, 1)
    const up = moveSheetRichTextEditorCaret({ ...scene, caretAffinity: down.affinity }, down.offset, 'ArrowUp', down.preferredX)
    assert.equal(up.offset, 2); assert.equal(up.affinity, 'upstream')
  })
})

describe('cell rich text font', () => {
  // Draft: these contracts have not been executed.
  const range = { startRow: 0, endRow: 0, startCol: 0, endCol: 0 }
  function sample() {
    const book = createBlankWorkbook(), cell = createCell(0, 0, 'abcd')
    book.id = 'rich-font-contract'; book.calculationMode = 'manual'
    cell.style.font.bold = true
    cell.richText = [{ id: 'first', text: 'ab', fontFamily: 'Arial', bold: false, font: { size: 9, italic: true, vendor: 7 } },
      { id: 'second', text: 'cd', font: { family: 'Georgia', size: 20 }, hyperlink: 'https://example.test', vendor: { keep: true } }]
    book.sheets[0].cells['0:0'] = cell
    return book
  }

  test('run aliases override inherited fonts while links and unknown fields keep their source ownership', () => {
    const cell = toExcelCellView(sample().sheets[0].cells['0:0']), run = cell.richText[0], before = structuredClone(run)
    const view = sheetCellRichTextRunView(cell, run)
    assert.equal(view.fontFamily, 'Arial'); assert.equal(view.fontSize, 9); assert.equal(view.bold, false); assert.equal(view.italic, true)
    const result = setSheetCellRichTextFont(cell.richText, 'family', 'Aptos')
    assert.equal(result.changed, true); assert.equal(result.runs[0].fontFamily, 'Aptos'); assert.equal(result.runs[0].font.family, 'Aptos')
    assert.equal(result.runs[0].font.vendor, 7); assert.equal(result.runs[1].hyperlink, 'https://example.test')
    result.runs[1].vendor.keep = false
    assert.equal(cell.richText[1].vendor.keep, true); assert.deepEqual(run, before)
  })

  test('reset removes both authored representations and keeps unrelated font and vendor fields', () => {
    const runs = [{ id: 'source', text: 'x', color: '#ff0000', font: { color: '#ff0000', bold: false, vendor: 5 }, vendor: { keep: 1 } }]
    const result = setSheetCellRichTextFont(runs, 'color', null)
    assert.deepEqual(result.runs, [{ id: 'source', text: 'x', font: { bold: false, vendor: 5 }, vendor: { keep: 1 } }])
    assert.equal(setSheetCellRichTextFont(result.runs, 'color', null).changed, false)
    assert.equal(runs[0].color, '#ff0000')
  })

  test('mixed state reads selected run intervals and uses the preceding run at an insertion boundary', () => {
    const cell = toExcelCellView(sample().sheets[0].cells['0:0'])
    assert.deepEqual(sheetCellFontValues(cell, 'bold'), [false, true])
    assert.deepEqual(sheetCellFontValues(cell, 'size', { start: 2, end: 4 }), [20])
    assert.deepEqual(sheetCellFontValues(cell, 'size', { start: 2, end: 2 }), [9])
    assert.deepEqual(sheetCellFontValues(cell, 'size', { start: 3, end: 3 }), [20])
    assert.deepEqual(sheetCellFontValues({ ...cell, formula: '=1' }, 'size'), [11])
  })

  test('whole-cell model and standalone font commands replace visible run styles and leave source content intact', () => {
    const book = sample(), sheet = book.sheets[0], view = toExcelWorkbookView(book).sheets[0], before = structuredClone(sheet.cells['0:0'])
    for (const action of [{ kind: 'family', value: 'Verdana' }, { kind: 'size', value: 14.5 },
      { kind: 'mark', field: 'italic', value: false }, { kind: 'color', field: 'color', value: '#102030' }]) {
      assert.equal(applySheetFontFormatCommand(sheet, [range], action), true)
      assert.equal(applySheetViewFontFormatCommand(view, [range], action), true)
      assert.deepEqual(sheet.cells['0:0'].richText, view.cells.A1.richText)
      assert.equal(applySheetFontFormatCommand(sheet, [range], action), false)
      assert.equal(applySheetViewFontFormatCommand(view, [range], action), false)
    }
    const cell = sheet.cells['0:0']
    assert.equal(cell.value, before.value); assert.equal(cell.dataType, before.dataType); assert.equal(cell.display, before.display)
    assert.deepEqual(cell.richText.map(run => run.id), ['first', 'second']); assert.equal(cell.richText[1].hyperlink, before.richText[1].hyperlink)
    assert.equal(cell.richText[0].font.vendor, 7)
  })

  test('a mixed bold toggle changes the explicit false run even when the cell default is already bold', () => {
    const sheet = sample().sheets[0]
    assert.equal(applySheetFontFormatCommand(sheet, [range], { kind: 'mark', field: 'bold' }), true)
    assert.deepEqual(sheetCellFontValues(toExcelCellView(sheet.cells['0:0']), 'bold'), [true, true])
    assert.equal(applySheetFontFormatCommand(sheet, [range], { kind: 'mark', field: 'bold', value: true }), false)
    assert.equal(applySheetFontFormatCommand(sheet, [range], { kind: 'mark', field: 'bold' }), true)
    assert.deepEqual(sheetCellFontValues(toExcelCellView(sheet.cells['0:0']), 'bold'), [false, false])
  })

  test('background edits do not overwrite rich fonts while text-color reset clears run overrides', () => {
    const sheet = sample().sheets[0], cell = sheet.cells['0:0']
    cell.richText[0].color = '#aabbcc'; const before = structuredClone(cell.richText)
    applySheetFontFormatCommand(sheet, [range], { kind: 'color', field: 'background', value: '#ddeeff' })
    assert.deepEqual(cell.richText, before)
    applySheetFontFormatCommand(sheet, [range], { kind: 'color', field: 'color', value: null })
    assert.equal(cell.richText[0].color, undefined); assert.equal(cell.richText[0].font.italic, true)
    assert.equal(cell.richText[1].hyperlink, 'https://example.test')
  })

  test('filtered rows remain unchanged and protected range rejection is atomic across rich-text cells', () => {
    const sheet = sample().sheets[0]
    sheet.cells['1:0'] = { ...structuredClone(sheet.cells['0:0']), id: '1:0', row: 1 }
    sheet.autoFilter = { range: { ...range, endRow: 2 }, columns: {}, filteredRows: [1] }
    const filtered = structuredClone(sheet.cells['1:0'])
    applySheetFontFormatCommand(sheet, [{ ...range, endRow: 1 }], { kind: 'size', value: 30 })
    assert.deepEqual(sheet.cells['1:0'], filtered)
    sheet.rangeProtectionRules = [{ id: 'locked', permissionId: 'locked', ownerUserId: 'remote', allowedUserIds: [], editState: 'onlyMe',
      viewState: 'othersCanView', description: '', ranges: [{ ...range, startRow: 1, endRow: 1 }] }]
    const before = structuredClone(sheet)
    assert.throws(() => applySheetFontFormatCommand(sheet, [{ ...range, endRow: 1 }], { kind: 'family', value: 'Arial' }))
    assert.deepEqual(sheet, before)
  })
})

describe('cell rich text scroll', () => {
  // Draft only. No test runner, browser or performance verification has been executed.
  const extent = () => ({ clip: { x: 20, y: 30, width: 100, height: 80 }, contentWidth: 600, contentHeight: 480 })

  test('pointer positions inside the visible clip keep scroll still while all results stay within content extents', () => {
    const frame = extent(), current = { left: 200, top: 150 }
    for (const pointer of [{ x: 20, y: 30 }, { x: 120, y: 110 }, { x: 60, y: 50 }]) {
      assert.deepEqual(stepSheetRichTextEditorDragScroll(frame, current, pointer, 16), current)
    }
    assert.deepEqual(clampSheetRichTextEditorScroll(frame, { left: -10, top: 1000 }), { left: 0, top: 400 })
    assert.deepEqual(clampSheetRichTextEditorScroll({ ...frame, contentWidth: 50, contentHeight: 40 }, current), { left: 0, top: 0 })
  })

  test('captured pointer scrolling has symmetric directions, distance-based speed and a finite screen-speed cap', () => {
    const frame = extent(), current = { left: 200, top: 150 }
    const right = stepSheetRichTextEditorDragScroll(frame, current, { x: 130, y: 120 }, 16)
    const left = stepSheetRichTextEditorDragScroll(frame, current, { x: 10, y: 20 }, 16)
    assert.ok(Math.abs(right.left - current.left - 3.2) < 1e-9)
    assert.ok(Math.abs(right.top - current.top - 3.2) < 1e-9)
    assert.ok(Math.abs(current.left - left.left - 3.2) < 1e-9)
    assert.ok(Math.abs(current.top - left.top - 3.2) < 1e-9)
    const near = stepSheetRichTextEditorDragScroll(frame, current, { x: 121, y: 50 }, 16)
    const far = stepSheetRichTextEditorDragScroll(frame, current, { x: 10000, y: 50 }, 16)
    assert.ok(near.left > current.left && near.left < right.left)
    assert.ok(Math.abs(far.left - current.left - 19.2) < 1e-9)
    assert.equal(far.top, current.top)
  })

  test('a stationary pointer advances every frame until the bound and can reverse away from that bound', () => {
    const frame = extent(), pointer = { x: 300, y: 300 }
    let scroll = { left: 0, top: 0 }
    const first = stepSheetRichTextEditorDragScroll(frame, scroll, pointer, 16)
    const second = stepSheetRichTextEditorDragScroll(frame, first, pointer, 16)
    assert.ok(second.left > first.left && second.top > first.top)
    for (let at = 0; at < 100; at++) scroll = stepSheetRichTextEditorDragScroll(frame, scroll, pointer, 16)
    assert.deepEqual(scroll, { left: 500, top: 400 })
    assert.deepEqual(stepSheetRichTextEditorDragScroll(frame, scroll, pointer, 16), scroll)
    const reverse = stepSheetRichTextEditorDragScroll(frame, scroll, { x: -100, y: -100 }, 16)
    assert.ok(reverse.left < scroll.left && reverse.top < scroll.top)
  })

  test('scroll follows elapsed frame time while late frames receive at most 64 milliseconds of movement', () => {
    const frame = extent(), pointer = { x: 140, y: 130 }, current = { left: 100, top: 100 }
    const one = stepSheetRichTextEditorDragScroll(frame, current, pointer, 16)
    const two = stepSheetRichTextEditorDragScroll(frame, one, pointer, 16)
    const sameDuration = stepSheetRichTextEditorDragScroll(frame, current, pointer, 32)
    assert.ok(Math.abs(two.left - sameDuration.left) < 1e-9)
    assert.ok(Math.abs(two.top - sameDuration.top) < 1e-9)
    assert.deepEqual(stepSheetRichTextEditorDragScroll(frame, current, pointer, 10000),
      stepSheetRichTextEditorDragScroll(frame, current, pointer, 64))
  })

  test('invalid timing, hidden clips and malformed coordinates cannot create nonfinite view scroll', () => {
    const frame = extent(), current = { left: 20, top: 30 }, pointer = { x: 200, y: 200 }
    for (const elapsed of [0, -1, NaN, Infinity]) assert.deepEqual(stepSheetRichTextEditorDragScroll(frame, current, pointer, elapsed), current)
    assert.deepEqual(stepSheetRichTextEditorDragScroll(frame, current, { x: NaN, y: 200 }, 16), current)
    assert.deepEqual(stepSheetRichTextEditorDragScroll(frame, current, { x: 200, y: Infinity }, 16), current)
    for (const clip of [{ ...frame.clip, width: 0 }, { ...frame.clip, height: -1 }, { ...frame.clip, x: Infinity }]) {
      assert.deepEqual(stepSheetRichTextEditorDragScroll({ ...frame, clip }, current, pointer, 16), current)
    }
    assert.deepEqual(clampSheetRichTextEditorScroll({ ...frame, contentWidth: Infinity, contentHeight: NaN }, { left: Infinity, top: -1 }), { left: 0, top: 0 })
  })
})
