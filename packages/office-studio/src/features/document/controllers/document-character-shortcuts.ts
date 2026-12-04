/** ONLYOFFICE Word's NonBreakingSpace / NonBreakingHyphen shortcuts. */
export function documentNonbreakingCharacterShortcut(event: Pick<KeyboardEvent, 'ctrlKey' | 'metaKey' | 'shiftKey' | 'altKey' | 'code'>): string | undefined {
  if (!(event.ctrlKey || event.metaKey) || !event.shiftKey || event.altKey) return undefined
  return event.code === 'Space' ? '\u00a0' : event.code === 'Minus' ? '\u2011' : undefined
}
