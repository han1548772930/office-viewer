/** Palette data follows Univer v1.6.0 themes/src/default.ts (Apache-2.0,
 * Copyright 2023-present DreamNum Co., Ltd.). UI rendering uses Ant tokens. */
import { WORKBENCH_ACCENTS, type WorkbenchAccent } from './workbench-display'

export const WORKBENCH_THEME_PALETTES = ['primary', 'gray', 'blue', 'red', 'orange', 'yellow', 'green', 'jiqing', 'indigo', 'purple', 'pink'] as const
export type WorkbenchThemePaletteName = typeof WORKBENCH_THEME_PALETTES[number]
export type WorkbenchThemePalette = Record<number, string>
export type WorkbenchTheme = Record<WorkbenchThemePaletteName, WorkbenchThemePalette> & {
  'loop-color': Record<number, string>
  highlight: { background: Record<number, { color: string; alpha: number }> }
}

const defaultTheme: WorkbenchTheme = {
  primary: { 50: '#F3F5FF', 100: '#E9EDFF', 200: '#D2DAFA', 300: '#BAC6F8', 400: '#6280F9', 500: '#466AF7', 600: '#2C53F1', 700: '#143EE3', 800: '#083AD1', 900: '#1033BF' },
  gray: { 0: '#FFFFFF', 50: '#F9FAFB', 100: '#EEEFF1', 200: '#E3E5EA', 300: '#A8B0BD', 400: '#7D8698', 500: '#4E5565', 600: '#31363F', 700: '#272A2F', 800: '#1F2124', 900: '#1B1C1F', 1000: '#000000' },
  blue: { 50: '#EBF5FF', 100: '#E1EFFE', 200: '#C3DDFD', 300: '#A4CAFE', 400: '#76A9FA', 500: '#3F83F8', 600: '#1C64F2', 700: '#1A56DB', 800: '#1E429F', 900: '#233876' },
  red: { 50: '#FDF2F2', 100: '#FDE8E8', 200: '#FBD5D5', 300: '#F8B4B4', 400: '#F98080', 500: '#F05252', 600: '#E02424', 700: '#C81E1E', 800: '#9B1C1C', 900: '#771D1D' },
  orange: { 50: '#FFF8F1', 100: '#FEECDC', 200: '#FCD9BD', 300: '#FDBA8C', 400: '#FF8A4C', 500: '#FF5A1F', 600: '#D03801', 700: '#B43403', 800: '#8A2C0D', 900: '#771D1D' },
  yellow: { 50: '#FDFCEA', 100: '#FFF4B9', 200: '#FCDC6A', 300: '#FAC815', 400: '#F1B312', 500: '#D49D0F', 600: '#AB7F0E', 700: '#9A6D15', 800: '#725213', 900: '#634312' },
  green: { 50: '#F3FAF7', 100: '#DEF7EC', 200: '#BCF0DA', 300: '#84E1BC', 400: '#31C48D', 500: '#0DA471', 600: '#057A55', 700: '#046C4E', 800: '#03543F', 900: '#014737' },
  jiqing: { 50: '#EDFAFA', 100: '#D5F5F6', 200: '#AFECEF', 300: '#7EDCE2', 400: '#16BDCA', 500: '#0694A2', 600: '#047481', 700: '#036672', 800: '#05505C', 900: '#014451' },
  indigo: { 50: '#F3F5FF', 100: '#E9EDFF', 200: '#D2DAFA', 300: '#BAC6F8', 400: '#6280F9', 500: '#466AF7', 600: '#2C53F1', 700: '#143EE3', 800: '#083AD1', 900: '#1033BF' },
  purple: { 50: '#F6F5FF', 100: '#EDEBFE', 200: '#DCD7FE', 300: '#CABFFD', 400: '#AC94FA', 500: '#9061F9', 600: '#7E3AF2', 700: '#6C2BD9', 800: '#5521B5', 900: '#4A1D96' },
  pink: { 50: '#FDF2F8', 100: '#FCE8F3', 200: '#FAD1E8', 300: '#F8B4D9', 400: '#F17EB8', 500: '#E74694', 600: '#D61F69', 700: '#BF125D', 800: '#99154B', 900: '#751A3D' },
  'loop-color': { 1: 'purple.400', 2: 'green.500', 3: 'blue.500', 4: 'yellow.400', 5: 'pink.300', 6: 'jiqing.600', 7: 'orange.400', 8: 'gray.800', 9: 'indigo.500', 10: 'red.300', 11: 'green.600', 12: 'yellow.700' },
  highlight: { background: {
    1: { color: 'purple.500', alpha: 0.3 }, 2: { color: 'red.500', alpha: 0.3 }, 3: { color: 'orange.400', alpha: 0.3 }, 4: { color: 'green.400', alpha: 0.3 },
    5: { color: 'blue.500', alpha: 0.3 }, 6: { color: 'primary.500', alpha: 0.3 }, 7: { color: 'pink.500', alpha: 0.3 }, 8: { color: 'gray.400', alpha: 0.3 },
    9: { color: 'purple.500', alpha: 0.15 }, 10: { color: 'red.500', alpha: 0.15 }, 11: { color: 'orange.400', alpha: 0.15 }, 12: { color: 'green.400', alpha: 0.15 },
    13: { color: 'blue.500', alpha: 0.15 }, 14: { color: 'primary.500', alpha: 0.15 }, 15: { color: 'pink.500', alpha: 0.15 }, 16: { color: 'gray.400', alpha: 0.15 },
  } },
}

function object(value: unknown, name: string): Record<string, unknown> {
  if (!value || typeof value !== 'object' || Array.isArray(value)) throw new TypeError(`工作台主题 ${name} 必须是对象。`)
  return value as Record<string, unknown>
}
function color(value: unknown, name: string): string {
  if (typeof value !== 'string' || !value.trim() || value.length > 256) throw new TypeError(`工作台主题 ${name} 颜色无效。`)
  return value
}
function palette(value: unknown, name: string, expected: WorkbenchThemePalette): WorkbenchThemePalette {
  const input = object(value, name), result: WorkbenchThemePalette = {}
  for (const shade of Object.keys(expected)) result[Number(shade)] = color(input[shade], `${name}.${shade}`)
  return result
}
/** Validate and copy the fixed public palette DTO before publishing any state. */
export function normalizeWorkbenchTheme(value: unknown): WorkbenchTheme {
  const input = object(value, 'theme'), result = {} as Record<WorkbenchThemePaletteName, WorkbenchThemePalette>
  for (const name of WORKBENCH_THEME_PALETTES) result[name] = palette(input[name], name, defaultTheme[name])
  const loop = palette(input['loop-color'], 'loop-color', defaultTheme['loop-color'])
  const highlight = object(object(input.highlight, 'highlight').background, 'highlight.background')
  const background: WorkbenchTheme['highlight']['background'] = {}
  for (const key of Object.keys(defaultTheme.highlight.background)) {
    const item = object(highlight[key], `highlight.background.${key}`)
    if (typeof item.alpha !== 'number' || !Number.isFinite(item.alpha) || item.alpha < 0 || item.alpha > 1) throw new RangeError('工作台主题高亮透明度必须在 0 到 1 之间。')
    background[Number(key)] = { color: color(item.color, `highlight.background.${key}.color`), alpha: item.alpha }
  }
  return { ...result, 'loop-color': loop, highlight: { background } }
}
export function defaultWorkbenchTheme(): WorkbenchTheme { return normalizeWorkbenchTheme(defaultTheme) }
export function workbenchThemeAccent(value: WorkbenchTheme): WorkbenchAccent | undefined {
  return (Object.keys(WORKBENCH_ACCENTS) as WorkbenchAccent[]).find(name => WORKBENCH_ACCENTS[name].toLowerCase() === value.primary[600]?.toLowerCase())
}
/** Preset changes replace the primary palette while preserving other author configuration. */
export function workbenchThemeForAccent(accent: WorkbenchAccent, previous: WorkbenchTheme): WorkbenchTheme {
  if (!Object.hasOwn(WORKBENCH_ACCENTS, accent)) throw new RangeError('工作台强调色无效。')
  const next = normalizeWorkbenchTheme(previous)
  const source = accent === 'dark-blue' ? defaultTheme.blue : accent === 'blue' ? defaultTheme.primary : defaultTheme[accent]
  next.primary = { ...source, 600: WORKBENCH_ACCENTS[accent] }
  return next
}
