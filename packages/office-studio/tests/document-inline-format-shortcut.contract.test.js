import { expect, test } from 'vitest'
import { documentInlineFormatShortcut } from '../src/features/document/controllers/document-character-shortcuts'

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
