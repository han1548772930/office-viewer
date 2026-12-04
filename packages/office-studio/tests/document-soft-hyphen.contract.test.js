import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createRun } from '../src/features/document/model/document-model.ts'
import { positionLine, wrapRuns } from '../src/features/document/layout/document-text-layout.ts'
import { DocumentTextScenePainter } from '../src/features/document/rendering/document-text-scene.ts'
import { sheetShapeTextWritingMeasurer } from '../src/features/sheet-shapes/sheet-shape-text-writing.ts'

const sourceText = line => line.glyphs.map(glyph => glyph.text).join('')
const displayedText = line => line.glyphs.map(glyph => glyph.displayText ?? glyph.text).join('').replaceAll('\u00ad', '')
const fixed = { measure: text => [...text].filter(value => value !== '\u00ad').length * 10 }
function wrap(text, width, options = {}) { return wrapRuns([createRun(text)], width, fixed, false, 14.67, undefined, undefined, options) }
function sourcePreserved(lines, source) {
  assert.equal(lines.map(sourceText).join(''), source)
  for (const line of lines) for (const glyph of line.glyphs) assert.equal(source.slice(glyph.offset, glyph.end), glyph.text)
}

test('SHY is hidden on a fitting line and becomes a dash only at its selected wrap', () => {
  const source = 'ab\u00adcd', wide = wrap(source, 60), narrow = wrap(source, 35)
  assert.deepEqual(wide.map(displayedText), ['abcd']); assert.equal(wide[0].width, 40)
  assert.ok(wide[0].glyphs.every(glyph => glyph.displayText === undefined))
  assert.deepEqual(narrow.map(displayedText), ['ab-', 'cd']); assert.equal(narrow[0].width, 30)
  assert.equal(narrow[0].glyphs.at(-1).text, '\u00ad'); assert.equal(narrow[0].glyphs.at(-1).displayText, '-')
  assert.equal(narrow[0].end, 3); assert.equal(narrow[1].start, 3)
  sourcePreserved(wide, source); sourcePreserved(narrow, source)
})

test('paragraph/hard ends and disabled soft wrapping never force a discretionary dash', () => {
  for (const source of ['ab\u00ad', 'ab\u00ad\ncd', 'ab\u00ad\u2028cd']) {
    const lines = wrap(source, 50)
    assert.ok(lines.flatMap(line => line.glyphs).every(glyph => glyph.displayText === undefined))
    assert.equal(displayedText(lines[0]), 'ab')
  }
  const lines = wrap('ab\u00adcd', 25, { softWrap: false })
  assert.equal(lines.length, 1); assert.equal(displayedText(lines[0]), 'abcd'); assert.equal(lines[0].width, 40)
})

test('the dash participates in the width budget and an earlier discretionary break wins', () => {
  const source = 'ab\u00adcd\u00adef', lines = wrap(source, 45)
  assert.deepEqual(lines.map(displayedText), ['ab-', 'cdef'])
  assert.ok(lines.every(line => line.width <= 45)); sourcePreserved(lines, source)
  const small = wrap('ab\u00adcd', 25)
  assert.ok(small.every(line => line.width <= 25)); sourcePreserved(small, 'ab\u00adcd')
  assert.ok(small.every(line => !sourceText(line).startsWith('\u00ad')))
})

test('physical shaping receives the shown dash and maps clusters back to original source', () => {
  const calls = [], source = 'ab\u00adcd'
  const measurer = { ...fixed,
    bidi: text => ({ text, levels: new Uint8Array(text.length), baseLevels: new Uint8Array(text.length), paragraphLevel: 0 }),
    shape: (text, _font, direction) => {
      calls.push(text)
      const width = fixed.measure(text)
      return { text, direction, width, byteLength: 0, clusters: [{ native: true, start: 0, end: text.length, width,
        paths: [], ascender: 10, descender: 3, carets: Array.from({ length: text.length + 1 }, (_, offset) => ({ offset, x: fixed.measure(text.slice(0, offset)) })) }] }
    },
  }
  const lines = wrapRuns([createRun(source)], 35, measurer)
  assert.ok(calls.includes('ab-')); assert.deepEqual(lines.map(displayedText), ['ab-', 'cd'])
  assert.equal(lines[0].glyphs[0].text, 'ab\u00ad'); assert.equal(lines[0].glyphs[0].displayText, 'ab-')
  assert.deepEqual(lines[0].glyphs[0].shaped.carets.at(-1), { offset: 3, x: 30 }); sourcePreserved(lines, source)
})

test('native scene commands show a wrapped hyphen and retain source runs through reflow', () => {
  const source = 'ab\u00adcd', runs = [createRun('ab', { bold: true }), createRun('\u00ad', { italic: true }), createRun('cd')]
  const original = structuredClone(runs), lines = wrapRuns(runs, 35, fixed)
  const commands = [], painter = new DocumentTextScenePainter(commands, { x: value => value, y: value => value, scale: 1,
    clip: { x: 0, y: 0, width: 300, height: 300 } })
  for (const raw of lines) {
    const line = positionLine(raw, { blockId: 'paragraph' }, 0, 0, 35, 20, 0, 'left', false)
    for (const glyph of line.glyphs) painter.append(glyph, line.baseline, '#000000')
    painter.flush()
  }
  assert.equal(commands.filter(command => command.kind === 'text').map(command => command.text).join(''), 'ab-cd')
  assert.ok(commands.some(command => command.text === '-' && command.font.includes('italic')))
  const wide = wrapRuns(runs, 100, fixed)
  assert.ok(wide[0].glyphs.every(glyph => glyph.displayText === undefined)); assert.deepEqual(runs, original)
  sourcePreserved(lines, source); sourcePreserved(wide, source)
})

test('a visible discretionary dash retains its preceding RTL level at a mixed-direction line end', () => {
  const source = 'אב\u00adגד'
  const measurer = { ...fixed, bidi: text => ({ text, levels: Uint8Array.from([1, 1, 1, 1, 1]), baseLevels: new Uint8Array(text.length), paragraphLevel: 0 }) }
  const raw = wrapRuns([createRun(source)], 35, measurer)[0]
  const line = positionLine(raw, { blockId: 'paragraph' }, 0, 0, 35, 20, 0, 'left', false)
  const shy = line.glyphs.find(glyph => glyph.text === '\u00ad')
  assert.equal(shy.displayText, '-'); assert.equal(shy.direction, 'rtl'); assert.equal(shy.bidiLevel, 1)
  assert.equal(shy.x, 0); assert.equal(line.glyphs[0].x, 20)
})

test('stacked Sheets shape text keeps hidden SHY zero-width and measures only the visible dash', () => {
  const measured = [], adapter = sheetShapeTextWritingMeasurer('stacked', { measure: text => { measured.push(text); return fixed.measure(text) } })
  const line = positionLine(wrap('ab\u00adcd', 35)[0], { blockId: 'shape-text' }, 0, 0, 35, 20, 0, 'left', false)
  const visible = line.glyphs.find(glyph => glyph.text === '\u00ad'), hidden = { ...visible, displayText: undefined, width: 0 }
  assert.equal(adapter.glyphTransform(hidden, line), undefined); assert.deepEqual(measured, [])
  assert.ok(adapter.glyphTransform(visible, line)); assert.deepEqual(measured, ['-'])
  measured.length = 0
  assert.equal(adapter.measurer.measure('a\u00adb', '16px Georgia'), 32)
  assert.ok(!measured.includes('\u00ad'))
  const shapedInputs = [], shapedAdapter = sheetShapeTextWritingMeasurer('stacked', { ...fixed, nativeShape: (text, _font, direction) => {
    shapedInputs.push(text)
    return { text, direction, width: 10, byteLength: 0, clusters: [{ start: 0, end: text.length, width: 10, native: true,
      paths: [], ascender: 10, descender: 3, carets: [{ offset: 0, x: 0 }, { offset: text.length, x: 10 }] }] }
  } })
  const shaped = shapedAdapter.measurer.nativeShape('a\u00adb', '16px Georgia', 'ltr')
  assert.deepEqual(shapedInputs, ['a', 'b']); assert.equal(shaped.width, 32)
  assert.deepEqual(shaped.clusters.map(cluster => [cluster.start, cluster.end, cluster.width]), [[0, 1, 16], [1, 2, 0], [2, 3, 16]])
  assert.ok(shaped.clusters[1].carets.every(caret => caret.x === 0))
})

test('the Rust-outline scene path paints a selected SHY glyph without replacing source text', () => {
  const line = positionLine(wrap('ab\u00adcd', 35)[0], { blockId: 'outline' }, 0, 0, 35, 20, 0, 'left', false)
  const glyph = line.glyphs.find(value => value.text === '\u00ad'), outline = {
    commands: new Uint8Array([0, 1]), coordinates: new Float64Array(12), start: 0, end: 2, bounds: { x: 0, y: -3, width: 10, height: 1 },
  }
  glyph.shaped = { start: 0, end: 1, width: 10, ascender: 10, descender: 3,
    carets: [{ offset: 0, x: 0 }, { offset: 1, x: 10 }], paths: [{ outline, x: 0, y: 0 }] }
  const commands = [], calls = [], canvas = {}, painter = new DocumentTextScenePainter(commands, {
    x: value => value, y: value => value, scale: 1, clip: { x: 0, y: 0, width: 300, height: 300 },
    raster: { get(value, color, scale) { calls.push({ value, color, scale }); return { canvas, bounds: value.bounds } } },
  })
  painter.append(glyph, line.baseline, '#123456'); painter.flush()
  assert.equal(calls.length, 1); assert.equal(calls[0].value, outline)
  assert.equal(commands[0].kind, 'image'); assert.equal(commands[0].source, canvas)
  assert.equal(glyph.text, '\u00ad'); assert.equal(glyph.displayText, '-')
})
