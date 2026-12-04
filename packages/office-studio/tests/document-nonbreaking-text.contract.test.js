// Drafts for the production wrapper; synthetic metrics test breaks, not font fidelity.
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createRun } from '../src/features/document/model/document-model.ts'
import { wrapRuns } from '../src/features/document/layout/document-text-layout.ts'
import { documentLineBreakForbidden } from '../src/features/document/layout/document-line-breaking.ts'
import { documentNonbreakingCharacterShortcut } from '../src/features/document/controllers/document-character-shortcuts.ts'

const fixed = { measure: text => [...text].filter(value => !/[\u2060\ufeff]/u.test(value)).length * 10 }
const textOf = line => line.glyphs.map(glyph => glyph.text).join('')
function wrap(text, width, wordWrap = false, options = {}) {
  return wrapRuns([createRun(text)], width, fixed, wordWrap, 14.67, undefined, undefined, options)
}
function intact(lines, source) {
  assert.equal(lines.map(textOf).join(''), source)
  for (let index = 1; index < lines.length; index++) {
    assert.equal(documentLineBreakForbidden(textOf(lines[index - 1]), textOf(lines[index])), false)
    assert.equal(lines[index].start, lines[index - 1].end)
  }
  for (const line of lines) for (const glyph of line.glyphs) assert.equal(source.slice(glyph.offset, glyph.end), glyph.text)
}

for (const character of ['\u00a0', '\u202f', '\u2011', '\u2060', '\ufeff']) {
  for (const wordWrap of [false, true]) test('nonbreaking character ' + character.codePointAt(0).toString(16) + ' protects both sides with wordWrap=' + wordWrap, () => {
    const source = 'x a' + character + 'b', lines = wrap(source, 35, wordWrap)
    assert.deepEqual(lines.map(textOf), ['x ', 'a' + character + 'b']); intact(lines, source)
    const minimum = wrap('a' + character + 'b', 15, wordWrap)
    assert.equal(minimum.length, 1); assert.ok(minimum[0].width > 15)
  })
}

test('CJK, astral characters and style boundaries retain source offsets in an indivisible span', () => {
  const runs = [createRun('中 '), createRun('😀\u00a0', { bold: true }), createRun('文', { italic: true })]
  const source = runs.map(run => run.text).join('')
  const lines = wrapRuns(runs, 35, fixed, true)
  assert.deepEqual(lines.map(textOf), ['中 ', '😀\u00a0文']); intact(lines, source)
  assert.equal(lines[1].glyphs[0].end - lines[1].glyphs[0].offset, 2)
  assert.equal(lines[1].glyphs[0].run.bold, true); assert.equal(lines[1].glyphs.at(-1).run.italic, true)
})

test('physical-line shaping correction cannot split a glued span or lose its overflow', () => {
  const source = 'x a\u00a0b QQ'
  const runs = [createRun('x '), createRun('a\u00a0b'), createRun(' QQ')]
  const measurer = { ...fixed,
    bidi: text => ({ text, levels: new Uint8Array(text.length), baseLevels: new Uint8Array(text.length), paragraphLevel: 0 }),
    shape: (text, _font, direction, context) => {
      const advance = text.includes('\u00a0') && !context.after.includes('Q') ? 20 : 10
      return { text, direction, width: text.length * advance, byteLength: 0,
        clusters: [...text].map((_, index) => ({ start: index, end: index + 1, width: advance, paths: [], ascender: 10, descender: 3,
          carets: [{ offset: 0, x: 0 }, { offset: 1, x: advance }] })) }
    },
  }
  const lines = wrapRuns(runs, 65, measurer)
  assert.deepEqual(lines.map(textOf), ['x ', 'a\u00a0b QQ']); intact(lines, source)
  const oversized = wrapRuns([createRun('a\u00a0b')], 35, measurer)
  assert.equal(oversized.length, 1); assert.equal(oversized[0].width, 60)
})

test('ordinary spaces/hyphens remain opportunities and explicit line breaks override glue', () => {
  assert.ok(wrap('a b', 25).length > 1); assert.ok(wrap('a-b', 25).length > 1)
  assert.equal(documentLineBreakForbidden(' ', '\u00a0'), false)
  assert.equal(documentLineBreakForbidden('-', '\u2011'), false)
  assert.deepEqual(wrap('a\u00a0\nb', 25).map(textOf), ['a\u00a0', 'b'])
  const source = 'x a\u00a0b', noWrap = wrap(source, 15, true, { softWrap: false })
  assert.equal(noWrap.length, 1); assert.equal(textOf(noWrap[0]), source)
})

test('nonbreaking shortcuts accept platform command modifiers without consuming AltGr or plain typing', () => {
  const base = { ctrlKey: true, metaKey: false, shiftKey: true, altKey: false, code: 'Space' }
  assert.equal(documentNonbreakingCharacterShortcut(base), '\u00a0')
  assert.equal(documentNonbreakingCharacterShortcut({ ...base, ctrlKey: false, metaKey: true, code: 'Minus' }), '\u2011')
  for (const overrides of [{ altKey: true }, { shiftKey: false }, { ctrlKey: false }, { code: 'KeyN' }]) {
    assert.equal(documentNonbreakingCharacterShortcut({ ...base, ...overrides }), undefined)
  }
})
