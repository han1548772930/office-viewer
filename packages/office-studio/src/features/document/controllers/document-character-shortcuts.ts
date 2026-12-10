/** ONLYOFFICE Word's NonBreakingSpace / NonBreakingHyphen shortcuts. */
export function documentNonbreakingCharacterShortcut(event: Pick<KeyboardEvent, 'ctrlKey' | 'metaKey' | 'shiftKey' | 'altKey' | 'code'>): string | undefined {
  if (!(event.ctrlKey || event.metaKey) || !event.shiftKey || event.altKey) return undefined
  return event.code === 'Space' ? '\u00a0' : event.code === 'Minus' ? '\u2011' : undefined
}

type FormatChord = Pick<KeyboardEvent, 'ctrlKey' | 'metaKey' | 'shiftKey' | 'altKey' | 'code'>

export function documentFontSizeShortcut(event: FormatChord): -1 | 1 | undefined {
  if (event.ctrlKey === event.metaKey || event.altKey || event.shiftKey) return undefined
  return event.code === 'BracketLeft' ? -1 : event.code === 'BracketRight' ? 1 : undefined
}

/** Docs inline bindings from Univer docs-ui/shortcuts/toolbar.shortcut.ts. */
export function documentInlineFormatShortcut(event: FormatChord & Pick<KeyboardEvent, 'key'> & Partial<Pick<KeyboardEvent, 'keyCode'>>) {
  if (event.ctrlKey === event.metaKey || event.altKey) return undefined
  // The fixed UI shortcut service indexes native events by virtual key, not by the typed character.
  // Keep the key/code fallback for bridges that do not supply a native keyCode.
  if (event.keyCode) {
    if (event.shiftKey) return event.keyCode === 88 ? 'strike' : undefined
    switch (event.keyCode) {
      case 66: return 'bold'
      case 73: return 'italic'
      case 85: return 'underline'
      case 188: return 'subscript'
      case 190: return 'superscript'
      default: return undefined
    }
  }
  if (event.shiftKey) return event.code === 'KeyX' ? 'strike' : undefined
  if (event.code === 'Comma') return 'subscript'
  if (event.code === 'Period') return 'superscript'
  switch (event.key.toLowerCase()) {
    case 'b': return 'bold'
    case 'i': return 'italic'
    case 'u': return 'underline'
  }
}
