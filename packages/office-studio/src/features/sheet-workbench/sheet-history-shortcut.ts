type HistoryKey = Pick<KeyboardEvent, 'key' | 'keyCode' | 'altKey' | 'ctrlKey' | 'metaKey' | 'shiftKey' | 'defaultPrevented' | 'isComposing'>

/** Match Univer's virtual Z/Y bindings without consuming unrelated modifier chords.
 * Keep the workbench's existing Shift+Z redo alias on both desktop platforms. */
export function sheetHistoryDirection(event: HistoryKey): -1 | 1 | undefined {
  if (event.defaultPrevented || event.isComposing || event.keyCode === 229 || event.altKey || event.ctrlKey === event.metaKey) return
  const key = event.keyCode ? event.keyCode : event.key.toLowerCase()
  if (key === 90 || key === 'z') return event.shiftKey ? 1 : -1
  if ((key === 89 || key === 'y') && !event.shiftKey) return 1
}
