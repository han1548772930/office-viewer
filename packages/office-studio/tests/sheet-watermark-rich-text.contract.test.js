import assert from 'node:assert/strict'
import { test } from 'vitest'
import { normalizeSheetWatermarkRichText } from '../src/features/sheet-watermark/sheet-watermark-rich-text-model.ts'
import { layoutSheetWatermarkRichText, paintSheetWatermarkRichText } from '../src/features/sheet-watermark/sheet-watermark-rich-text-layout.ts'
import { createSheetWatermarkRichTextDraft } from '../src/features/sheet-watermark/sheet-watermark-rich-text-editor.ts'
import { createSheetWatermark } from '../src/features/sheet-watermark/sheet-watermark-model.ts'
import { documentRtlBidiText } from '../src/features/document/layout/document-bidi-line.ts'

// Deferred author/geometry contracts. These supplied metrics do not establish
// browser shaping, Word field updates, fonts, pixels or performance acceptance.
const run = text => ({ text, fontFamily: 'Arial', fontSize: 16, color: '#123456', opacity: .5,
  bold: false, italic: false, underline: false, strike: false, verticalAlign: 'baseline' })
const paragraph = text => ({ runs: [run(text)], align: 'left', direction: 'ltr', lineHeight: 1.2, spacingRule: 'auto',
  spaceBefore: 0, spaceAfter: 0, indentStart: 0, indentEnd: 0, indentFirstLine: 0 })
const author = text => ({ paragraphs: [paragraph(text)], width: 200, height: 100,
  marginLeft: 0, marginTop: 0, marginRight: 0, marginBottom: 0, anchor: 'top', wrap: false, fit: 'none' })
const measurer = { measure: (text, font) => Array.from(text).length * Number(/([\d.]+)px/u.exec(font)?.[1] ?? 16) / 2 }
function context(throws = false) {
  let depth = 0
  const value = { calls: [], save() { depth++; this.calls.push('save') }, restore() { depth--; this.calls.push('restore') },
    translate() {}, scale() {}, transform() {}, beginPath() {}, rect() {}, clip() {}, moveTo() {}, lineTo() {}, stroke() {},
    fillText() { if (throws) throw new Error('paint failure'); this.calls.push('text') }, get depth() { return depth } }
  return value
}

test('author roundtrip retains detached runs, explicit RTL characteristics and sorted native tab stops', () => {
  const value = author('Latin שלום\t12.34'); value.paragraphs[0].runs[0].rightToLeft = true
  value.paragraphs[0].defaultTabSize = 72
  value.paragraphs[0].tabStops = [{ position: 120, align: 'decimal', leader: 'none' }, { position: 40, align: 'right', leader: 'dots' }]
  const detached = normalizeSheetWatermarkRichText(value)
  assert.equal(detached.paragraphs[0].runs[0].rightToLeft, true)
  assert.deepEqual(detached.paragraphs[0].tabStops.map(stop => stop.position), [40, 120])
  detached.paragraphs[0].runs[0].text = 'Changed'; assert.equal(value.paragraphs[0].runs[0].text, 'Latin שלום\t12.34')
  assert.deepEqual(normalizeSheetWatermarkRichText(JSON.parse(JSON.stringify(value))), normalizeSheetWatermarkRichText(value))
})

test('tab positions use paragraph origin, aligned following text and a preserved source tab on every soft line', () => {
  const value = author('A\tB\u2028C\tD'), para = value.paragraphs[0]
  para.indentStart = 8; para.indentFirstLine = 4
  para.tabStops = [{ position: 40, align: 'right', leader: 'dots' }, { position: 80, align: 'bar', leader: 'none' }]
  const result = layoutSheetWatermarkRichText(value, measurer)
  assert.equal(result.lines.length, 2)
  for (const line of result.lines) {
    const last = line.glyphs.at(-1); assert.equal(last.x + last.width, 40)
    const tab = line.glyphs.find(glyph => glyph.text === '\t')
    assert.ok(tab?.tab); assert.equal(tab.end - tab.offset, 1); assert.equal(tab.tab.leader, 'dots')
    assert.deepEqual(line.tabBars, [80])
  }
  assert.equal(value.paragraphs[0].runs[0].text, 'A\tB\u2028C\tD')
  assert.equal(result.lines[1].start, 4)
})

test('default tabs follow their real pixel grid and do not become a four-space surrogate', () => {
  const value = author('A\tB'); value.paragraphs[0].defaultTabSize = 60
  const result = layoutSheetWatermarkRichText(value, measurer), tab = result.lines[0].glyphs.find(glyph => glyph.text === '\t')
  assert.equal(tab.width, 52); assert.equal(result.lines[0].glyphs.at(-1).x, 60)
})

test('normal-autofit caches affect real glyph metrics and line height while source text and styles remain unchanged', () => {
  const value = author('AB'), natural = layoutSheetWatermarkRichText(value, measurer)
  value.fontScale = .5; value.lineSpacingReduction = .25
  const fitted = layoutSheetWatermarkRichText(value, measurer)
  assert.equal(fitted.lines[0].glyphs.reduce((width, glyph) => width + glyph.width, 0), 8)
  assert.ok(Math.abs(fitted.lines[0].height - natural.lines[0].height * .5 * .75) < 1e-7)
  assert.equal(value.paragraphs[0].runs[0].fontSize, 16)
})

test('run RTL characteristics override weak and neutral UAX9 input without altering source addresses or other runs', () => {
  const source = 'L שלום -12, 😀 end', start = 2, end = source.length - 4
  const projected = documentRtlBidiText(source, [{ start, end }])
  assert.equal(projected.length, source.length); assert.equal(projected.slice(0, start), 'L '); assert.equal(projected.slice(end), ' end')
  assert.ok(projected.includes('-12,')); assert.ok(projected.includes('\u200f\u200f'))
  assert.equal(source, 'L שלום -12, 😀 end')
  assert.throws(() => documentRtlBidiText('A😀B', [{ start: 1, end: 2 }]), /源范围/)
  assert.throws(() => documentRtlBidiText(source, [{ start: 2, end: 9 }, { start: 8, end: 10 }]), /源范围/)
})

test('unknown, duplicate, nonfinite and over-budget author controls are rejected before layout', () => {
  for (const change of [value => { value.fontScale = 0 }, value => { value.lineSpacingReduction = 1 },
    value => { value.paragraphs[0].runs[0].rightToLeft = 'true' }, value => { value.paragraphs[0].defaultTabSize = NaN },
    value => { value.paragraphs[0].tabStops = [{ position: 40, align: 'left', leader: 'none' }, { position: 40, align: 'right', leader: 'none' }] },
    value => { value.paragraphs[0].tabStops = Array.from({ length: 4097 }, (_, index) => ({ position: index, align: 'left', leader: 'none' })) }]) {
    const value = author('A'); change(value); assert.throws(() => normalizeSheetWatermarkRichText(value), /SHEET_WATERMARK_INVALID/)
  }
})

test('stale geometry and invalid draw budgets fail before any Canvas mutation; draw failures restore ownership', () => {
  const value = author('AB'), layout = layoutSheetWatermarkRichText(value, measurer), target = context()
  for (const budget of [NaN, Infinity, -1, .5]) assert.throws(() => paintSheetWatermarkRichText(target, value, layout, budget), /绘制预算/)
  assert.deepEqual(target.calls, [])
  const changed = structuredClone(value); changed.fontScale = .5
  assert.throws(() => paintSheetWatermarkRichText(target, changed, layout, 100), /STALE_TEXT_LAYOUT/)
  const throwing = context(true); assert.throws(() => paintSheetWatermarkRichText(throwing, value, layout, 100), /paint failure/)
  assert.equal(throwing.depth, 0); assert.equal(throwing.calls.at(-1), 'restore')
})

test('uniform multiline draft upgrades to a real textbox with separate paragraphs and preserved author style', () => {
  const config = createSheetWatermark('text', { content: 'A\nB', fontSize: 22, color: '#336699' }).config.text
  const draft = createSheetWatermarkRichTextDraft(config)
  assert.equal(draft.paragraphs.length, 2); assert.deepEqual(draft.paragraphs.map(paragraph => paragraph.runs[0].text), ['A', 'B'])
  assert.ok(draft.paragraphs.every(paragraph => paragraph.runs[0].fontSize === 22 && paragraph.runs[0].color === '#336699'))
  assert.equal(normalizeSheetWatermarkRichText(draft).fit, 'none')
})
