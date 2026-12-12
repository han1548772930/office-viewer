/** Instance-local equivalent of sheets-note-ui.config.defaultNoteSize in CSS pixels. */
export interface SheetNoteSize { readonly width: number; readonly height: number }
export interface SheetNoteUiOptions { readonly defaultNoteSize?: SheetNoteSize }

const defaults: SheetNoteSize = Object.freeze({ width: 160, height: 72 })

export function normalizeDefaultNoteSize(value?: SheetNoteSize): SheetNoteSize {
  if (value === undefined) return defaults
  if (!value || typeof value !== 'object' || Array.isArray(value)) throw new TypeError('Invalid sheet note size.')
  const { width, height } = value
  if (![width, height].every(dimension => Number.isFinite(dimension) && dimension > 0)) throw new RangeError('Invalid sheet note dimensions.')
  return Object.freeze({ width, height })
}
