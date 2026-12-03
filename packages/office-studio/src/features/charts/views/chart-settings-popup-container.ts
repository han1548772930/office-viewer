import type { CSSProperties } from 'vue'

/** Editor popups use the document viewport portal independently of form scrollers. */
export function chartSettingsPopupContainer(trigger?: HTMLElement): HTMLElement {
  return trigger?.ownerDocument.body ?? document.body
}

// An absolute popup can enlarge the hidden document scroll area while its
// trigger moves inside the drawer. Fixed placement keeps both in viewport space.
const popupRoot: CSSProperties = { position: 'fixed', pointerEvents: 'auto' }
export const chartSettingsPopupConfig = { styles: { popup: { root: popupRoot } } }
