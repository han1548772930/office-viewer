import { expect, test } from 'vitest'
import { documentFontSizeShortcut, documentInlineFormatShortcut } from '../src/features/document/controllers/document-character-shortcuts'

test.each([
  [66, false, 'bold'], [73, false, 'italic'], [85, false, 'underline'],
  [88, true, 'strike'], [188, false, 'subscript'], [190, false, 'superscript'],
  [65, false, undefined], [88, false, undefined], [66, true, undefined],
])('native virtual key %i with shift=%s takes precedence over key text and physical code', (keyCode, shiftKey, expected) => {
  const chord = { key: 'b', code: 'KeyX', keyCode, shiftKey, ctrlKey: true, metaKey: false, altKey: false }
  expect(documentInlineFormatShortcut(chord)).toBe(expected)
})

test.each([['BracketLeft', -1], ['BracketRight', 1]])('%s changes size only with one command modifier', (code, expected) => {
  for (const ctrlKey of [true, false]) {
    const chord = { code, ctrlKey, metaKey: !ctrlKey, altKey: false, shiftKey: false }
    expect(documentFontSizeShortcut(chord)).toBe(expected)
    for (const overrides of [{ ctrlKey: true, metaKey: true }, { ctrlKey: false, metaKey: false }, { altKey: true }, { shiftKey: true }]) {
      expect(documentFontSizeShortcut({ ...chord, ...overrides })).toBeUndefined()
    }
  }
})

test.each([
  ['b', 'KeyB', false, 'bold'], ['I', 'KeyI', false, 'italic'], ['u', 'KeyU', false, 'underline'],
  ['X', 'KeyX', true, 'strike'], [',', 'Comma', false, 'subscript'], ['.', 'Period', false, 'superscript'],
])('%s requires its exact inline-format modifiers', (key, code, shiftKey, field) => {
  for (const ctrlKey of [true, false]) {
    const chord = { key, code, shiftKey, ctrlKey, metaKey: !ctrlKey, altKey: false }
    expect(documentInlineFormatShortcut(chord)).toBe(field)
    for (const overrides of [{ altKey: true }, { shiftKey: !shiftKey }, { ctrlKey: true, metaKey: true }, { ctrlKey: false, metaKey: false }]) {
      expect(documentInlineFormatShortcut({ ...chord, ...overrides })).toBeUndefined()
    }
  }
})
