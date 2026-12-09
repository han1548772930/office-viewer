/** ONLYOFFICE Word's NonBreakingSpace / NonBreakingHyphen shortcuts. */
export function documentNonbreakingCharacterShortcut(event: Pick<KeyboardEvent, 'ctrlKey' | 'metaKey' | 'shiftKey' | 'altKey' | 'code'>): string | undefined {
  if (!(event.ctrlKey || event.metaKey) || !event.shiftKey || event.altKey) return undefined
  return event.code === 'Space' ? '\u00a0' : event.code === 'Minus' ? '\u2011' : undefined
}

/** Docs inline bindings from Univer docs-ui/shortcuts/toolbar.shortcut.ts. */
export function documentInlineFormatShortcut(event: Pick<KeyboardEvent, 'ctrlKey' | 'metaKey' | 'shiftKey' | 'altKey' | 'key' | 'code'>) {
  if (event.ctrlKey === event.metaKey || event.altKey) return undefined
  if (event.shiftKey) return event.code === 'KeyX' ? 'strike' : undefined
  if (event.code === 'Comma') return 'subscript'
  if (event.code === 'Period') return 'superscript'
  switch (event.key.toLowerCase()) {
    case 'b': return 'bold'
    case 'i': return 'italic'
    case 'u': return 'underline'
  }
}
