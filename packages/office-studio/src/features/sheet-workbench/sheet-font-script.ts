import type { SheetFontScript } from '../../domain/model.ts'

/** Univer BaselineOffset uses 1/2/3; native Office fonts use vertAlign names. */
export function sheetFontScript(value: unknown): SheetFontScript | undefined {
  if (value === undefined || value === null) return undefined
  if (value === 1 || value === 'baseline' || value === 'normal' || value === 'none') return 'baseline'
  if (value === 2 || value === 'subscript' || value === 'sub') return 'subscript'
  if (value === 3 || value === 'superscript' || value === 'super') return 'superscript'
  throw new TypeError('字体基线必须是 baseline、subscript、superscript 或 BaselineOffset 1/2/3。')
}

export function sheetFontScriptPublicValue(value: SheetFontScript): 1 | 2 | 3 {
  return value === 'superscript' ? 3 : value === 'subscript' ? 2 : 1
}

export function sheetFontScriptCssValue(value: SheetFontScript): 'baseline' | 'super' | 'sub' {
  return value === 'superscript' ? 'super' : value === 'subscript' ? 'sub' : 'baseline'
}
