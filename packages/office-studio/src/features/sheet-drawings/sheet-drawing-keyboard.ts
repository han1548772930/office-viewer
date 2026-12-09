interface DrawingKeyboardEvent {
  defaultPrevented: boolean
  isComposing?: boolean
  keyCode?: number
  target?: EventTarget | null
  composedPath?(): EventTarget[]
}

interface DrawingKeyboardScope {
  host?: Element | null
  /** Only the editor's own Canvas input bridges may use a library button as the keyboard surface. */
  controls?: string
}

const inputControls = 'input,textarea,select,button,a[href],[contenteditable],[role="textbox"],[role="combobox"],[role="spinbutton"],[role="slider"],[role="button"],[role="checkbox"],[role="radio"],[role="switch"],[role="tab"],[role^="menuitem"]'

function element(value: EventTarget | null | undefined): Element | undefined {
  // DOM constructors belong to the embedding realm. Do not compare an iframe's
  // element with the main window's Element, or lose the inner target of a shadow event.
  const node = value as Element | null | undefined
  return node?.nodeType === 1 && typeof node.closest === 'function' ? node : undefined
}

export function sheetDrawingKeyboardAllowed(event: DrawingKeyboardEvent, scope: DrawingKeyboardScope = {}): boolean {
  if (event.defaultPrevented || event.isComposing || event.keyCode === 229) return false
  const path = event.composedPath?.() ?? [], targets = [event.target, ...path].flatMap(value => { const target = element(value); return target ? [target] : [] })
  const host = scope.host
  if ('host' in scope && (!host || !targets.some(target => target === host || host.contains(target)))) return false
  return targets.every(target => {
    const control = target.closest(inputControls)
    return !control || Boolean(scope.controls && control.matches(scope.controls)
      && (!scope.host || scope.host.contains(control)))
  })
}
