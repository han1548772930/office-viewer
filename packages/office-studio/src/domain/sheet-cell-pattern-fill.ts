/** Non-solid OOXML cell fills; colors are resolved RGB/ARGB, not automatic UI tokens. */
export const SHEET_CELL_PATTERNS = ['darkDown', 'darkGray', 'darkGrid', 'darkHorizontal', 'darkTrellis', 'darkUp', 'darkVertical',
  'gray0625', 'gray125', 'lightDown', 'lightGray', 'lightGrid', 'lightHorizontal', 'lightTrellis', 'lightUp', 'lightVertical', 'mediumGray'] as const
export type SheetCellPattern = typeof SHEET_CELL_PATTERNS[number]

export interface SheetCellPatternFill {
  pattern: SheetCellPattern
  foreground?: string | null
  background?: string | null
}

const nativeNames = new Map(SHEET_CELL_PATTERNS.map(name => [name.toLowerCase(), name]))

export function normalizeNativeSheetCellPattern(pattern: unknown, foreground: unknown, background: unknown): SheetCellPatternFill | undefined {
  const name = typeof pattern === 'string' ? nativeNames.get(pattern.toLowerCase()) : undefined
  return name === undefined ? undefined : { pattern: name,
    foreground: typeof foreground === 'string' ? foreground : null,
    background: typeof background === 'string' ? background : null }
}

export function normalizeSheetCellPatternFill(value: unknown): SheetCellPatternFill | null {
  if (value === null) return null
  if (typeof value !== 'object' || !value || Array.isArray(value)) throw new TypeError('Invalid spreadsheet pattern fill')
  const input = value as Record<string, unknown>
  const result = normalizeNativeSheetCellPattern(input.pattern, input.foreground, input.background)
  if (!result || Object.keys(input).some(key => !['pattern', 'foreground', 'background'].includes(key)) ||
    [input.foreground, input.background].some(color => color != null && (typeof color !== 'string' || !/^#(?:[0-9a-f]{6}|[0-9a-f]{8})$/i.test(color)))) {
    throw new TypeError('Invalid spreadsheet pattern fill')
  }
  return result
}
