import { interactionTint } from '../interaction-colors.ts'
import { parseColor } from '../geometry.ts'

export const SHEET_HEADER_FONT = '13px "Helvetica Neue", Helvetica, Arial, "PingFang SC", "Hiragino Sans GB", "Heiti SC", "Microsoft YaHei", "WenQuanYi Micro Hei", sans-serif'
export const SHEET_DEFAULT_TEXT_COLOR = '#000000'
export function sheetEditorCaretColor(background: string): string {
  const [red, green, blue] = parseColor(background)
  const luminance = [red, green, blue].map(value => value <= .04045 ? value / 12.92 : ((value + .055) / 1.055) ** 2.4)
  return luminance[0]! * .2126 + luminance[1]! * .7152 + luminance[2]! * .0722 > .179 ? '#000000' : '#ffffff'
}
export interface SpreadsheetInteractionTheme {
  primary: string; selectionFill: string; searchFill: string
  headerBackground: string; headerActiveBackground: string; headerText: string; headerBorder: string
  headerCornerBackground: string; headerMarker: string; outline: string; frozen: string
}
/** Fixed skeleton mixes gray.200 toward gray.900 by 7%; author gridline colors override this only at the scene boundary. */
export function sheetThemeGridlineColor(border: string, text: string): string {
  const first = parseColor(border), second = parseColor(text)
  return `#${first.slice(0, 3).map((value, index) => Math.round((value + (second[index]! - value) * .07) * 255).toString(16).padStart(2, '0')).join('')}`
}
export function createSpreadsheetInteractionTheme(input: Partial<SpreadsheetInteractionTheme> = {}): SpreadsheetInteractionTheme {
  const primary = input.primary ?? '#2C53F1'
  return {
    primary, selectionFill: interactionTint(primary, .07), searchFill: 'rgba(250,204,21,0.28)',
    headerBackground: '#F9FAFB', headerActiveBackground: interactionTint(primary, .07), headerText: '#1B1C1F', headerBorder: '#E3E5EA',
    headerCornerBackground: '#F9FAFB', headerMarker: '#A8B0BD', outline: '#4E5565', frozen: '#A8B0BD', ...input,
  }
}
