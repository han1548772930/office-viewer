import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph } from '../src/features/document/model/document-model.ts'
import { createDocumentContentControl } from '../src/features/document/services/content-controls.ts'
import { validateDocumentForms } from '../src/features/document/services/document-form-validation.ts'
import { documentFormCombLayoutContext, documentGlyphSourceRangeRect } from '../src/features/document/layout/document-form-comb-layout.ts'
import { wrapRuns, positionLine } from '../src/features/document/layout/document-text-layout.ts'
import { documentVisualCaretForPoint, documentVisualCaretStops, documentVisualHit } from '../src/features/document/layout/document-visual-caret.ts'
import { documentContentControlGeometry } from '../src/features/document/layout/content-control-geometry.ts'
import { layoutDocument } from '../src/features/document/layout/document-layout.ts'
import { DocumentTextScenePainter } from '../src/features/document/rendering/document-text-scene.ts'

// Unrun comb layout/selection/scene drafts. Real fonts, IME, Office and PDF
// acceptance remain scheduled for the unified validation phase.
const measurer = { measure: text => [...text].reduce((width, character) => width + (character === 'W' ? 30 : 8), 0) }
function fixture(text = 'A12Z', range = [1, 3], patch = {}) {
  const model = createBlankDocument(), block = createParagraph(text); block.id = 'p'; block.runs[0].fontSize = 12
  model.blocks = [block]; model.contentControls = []
  createDocumentContentControl(model, { id: 'comb', type: 'text', blockId: 'p', startOffset: range[0], endOffset: range[1],
    form: { required: true }, textForm: { maxCharacters: 4, comb: { widthTwips: 300, widthRule: 'exact' } }, ...patch })
  return model
}
function lines(model, width = 200, options = {}) {
  const controls = documentFormCombLayoutContext(model).get('p')
  return wrapRuns(model.blocks[0].runs, width, measurer, false, undefined, undefined, undefined, { combControls: controls, ...options })
}
const positioned = raw => positionLine(raw, { blockId: 'p' }, 0, 0, 200, 24, 0, 'left', false)

test('exact comb width reserves all cells and keeps following text outside the form', () => {
  const model = fixture(), before = JSON.stringify(model), raw = lines(model)[0], glyph = raw.glyphs.find(glyph => glyph.comb)
  assert.equal(glyph.width, 80); assert.equal(raw.width, 96)
  assert.deepEqual([glyph.offset, glyph.end, glyph.text], [1, 3, '12'])
  assert.equal(positioned(raw).glyphs.find(glyph => glyph.text === 'Z').x, 88)
  assert.equal(JSON.stringify(model), before)
})
test('an indivisible comb moves to the next line without splitting its source range', () => {
  const rows = lines(fixture(), 85), combRows = rows.filter(row => row.glyphs.some(glyph => glyph.comb))
  assert.equal(combRows.length, 1)
  assert.equal(combRows[0].glyphs.find(glyph => glyph.comb).width, 80)
  assert.equal(combRows[0].start, 1)
})
test('internal caret stops retain UTF-16 boundaries and distinguish content end from field edge', () => {
  const line = positioned(lines(fixture('A😀bZ', [1, 4]))[0])
  assert.equal(documentVisualCaretForPoint(line, { offset: 3 }).x, 28)
  assert.equal(documentVisualCaretForPoint(line, { offset: 4 }).x, 48)
  assert.equal(documentVisualCaretForPoint(line, { offset: 4, bidiAffinity: 'trailing' }).x, 88)
  assert.equal(documentVisualHit(line, 28).offset, 3)
  const edge = documentVisualHit(line, 88)
  assert.deepEqual(edge, { x: 88, offset: 4, affinity: 'trailing' })
  assert.equal(documentVisualCaretForPoint(line, { offset: edge.offset, bidiAffinity: edge.affinity }).x, 88)
  const stops = documentVisualCaretStops(line)
  assert.equal(new Set(stops.map(stop => `${stop.offset}:${stop.x}`)).size, stops.length)
})
test('minimum cell width accommodates wide glyphs while exact width stays fixed', () => {
  const model = fixture('W1', [0, 2])
  model.contentControls[0].textForm.comb.widthRule = 'atLeast'
  const minimum = lines(model)[0].glyphs.find(glyph => glyph.comb)
  assert.deepEqual(minimum.comb.cells.map(cell => cell.width), [30, 20, 20, 20])
  model.contentControls[0].textForm.comb.widthRule = 'exact'
  assert.equal(lines(model)[0].glyphs.find(glyph => glyph.comb).width, 80)
})
test('relative width uses font height and a required comb needs the full character count', () => {
  const model = fixture('12', [0, 2]); model.contentControls[0].textForm.comb.widthTwips = -150
  assert.equal(lines(model)[0].glyphs.find(glyph => glyph.comb).width, 96)
  assert.equal(validateDocumentForms(model).valid, false)
  model.contentControls[0].textForm.maxCharacters = 2
  assert.equal(validateDocumentForms(model).valid, true)
})
test('empty and placeholder fields retain geometry without inserting display characters into content', () => {
  const model = fixture('', [0, 0]), before = JSON.stringify(model)
  model.contentControls[0].textForm.comb.placeholderSymbol = '·'
  const raw = lines(model)[0], glyph = raw.glyphs.find(glyph => glyph.comb)
  assert.equal(glyph.width, 80); assert.equal(glyph.offset, glyph.end)
  assert.equal(glyph.comb.cells.map(cell => cell.glyph.text).join(''), '····')
  const layout = layoutDocument(model, measurer), geometry = documentContentControlGeometry(model, layout).find(item => item.control.id === 'comb')
  assert.equal(geometry.fragments[0].width, 80)
  assert.equal(model.blocks[0].runs[0].text, '')
  assert.equal(JSON.parse(before).blocks[0].runs[0].text, '')
})
test('comb scene centers glyphs, clips exact cells and paints configured border commands', () => {
  const model = fixture('W1', [0, 2]); model.contentControls[0].textForm.comb.border = { color: 'ff0000', style: 'dashed', widthPt: 0.75 }
  const line = positioned(lines(model)[0]), commands = []
  const painter = new DocumentTextScenePainter(commands, { x: value => value, y: value => value, scale: 1,
    clip: { x: 0, y: 0, width: 200, height: 100 } })
  painter.append(line.glyphs.find(glyph => glyph.comb), line.baseline, '#000000'); painter.flush()
  const borders = commands.filter(command => command.kind === 'rect'), text = commands.filter(command => command.kind === 'text')
  assert.equal(borders.length, 4); assert.deepEqual(borders[0].dash, [3, 2])
  assert.equal(text[0].x, -5); assert.equal(text[0].clip.width, 20)
  assert.equal(text[1].x, 26); assert.equal(text[1].clip.x, 20)
})
test('RTL comb caret coordinates mirror cell positions without changing source offsets', () => {
  const line = positioned(lines(fixture('אב', [0, 2]), 200, { direction: 'rtl' })[0])
  assert.equal(line.glyphs[0].direction, 'rtl')
  assert.equal(documentVisualCaretForPoint(line, { offset: 0 }).x, 80)
  assert.equal(documentVisualCaretForPoint(line, { offset: 1 }).x, 60)
})

test('partial selections cover their comb cells and expand partial surrogate pairs', () => {
  const line = positioned(lines(fixture('A😀bZ', [1, 4]))[0]), glyph = line.glyphs.find(glyph => glyph.comb)
  assert.deepEqual(documentGlyphSourceRangeRect(glyph, 3, 4), { x: 28, y: 0, width: 20, height: 24 })
  assert.deepEqual(documentGlyphSourceRangeRect(glyph, 2, 3), { x: 8, y: 0, width: 20, height: 24 })
  assert.equal(documentGlyphSourceRangeRect(glyph, 4, 5), undefined)
  glyph.direction = 'rtl'
  assert.deepEqual(documentGlyphSourceRangeRect(glyph, 3, 4), { x: 48, y: 0, width: 20, height: 24 })
})

test('a comb containing one space keeps its cell widths during paragraph justification', () => {
  const raw = lines(fixture('A Z ', [1, 2]))[0]
  const line = positionLine(raw, { blockId: 'p' }, 0, 0, 200, 24, 0, 'justify', true)
  assert.equal(line.glyphs.find(glyph => glyph.comb).width, 80)
  assert.equal(line.glyphs.at(-1).width, 104)
})

test('caret deduplication keeps ordinary edges and both visual positions at a bidi boundary', () => {
  const line = { x: 0, start: 0, end: 4, glyphs: [
    { x: 0, width: 8, offset: 0, end: 1, direction: 'ltr' },
    { x: 8, width: 8, offset: 2, end: 3, direction: 'rtl' },
    { x: 16, width: 8, offset: 1, end: 2, direction: 'rtl' },
    { x: 24, width: 8, offset: 3, end: 4, direction: 'ltr' },
  ] }
  for (const offset of [1, 3]) {
    assert.equal(documentVisualCaretForPoint(line, { offset, bidiAffinity: 'leading' }).x, 24)
    assert.equal(documentVisualCaretForPoint(line, { offset, bidiAffinity: 'trailing' }).x, 8)
  }
  const stops = documentVisualCaretStops(line)
  assert.equal(stops.filter(stop => stop.x === 16 && stop.offset === 2).length, 1)
  assert.equal(new Set(stops.map(stop => `${stop.offset}:${stop.x}`)).size, stops.length)
  const ordinary = { x: 0, start: 0, end: 2, glyphs: [line.glyphs[0], { x: 8, width: 8, offset: 1, end: 2, direction: 'ltr' }] }
  assert.deepEqual(documentVisualCaretStops(ordinary), [
    { x: 0, offset: 0, affinity: 'leading' }, { x: 8, offset: 1, affinity: 'leading' }, { x: 16, offset: 2, affinity: 'trailing' },
  ])
})
