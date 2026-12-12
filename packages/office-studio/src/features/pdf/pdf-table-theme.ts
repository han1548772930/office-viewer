import type { PdfTableCellStyle, PdfTableContent, PdfTableThemeOptions } from './pdf-structured-content.ts'

/** Univer 1.6.3 table/theme.d.ts and pdfs Nf/V/Lf; independently implemented metadata. */
export const DEFAULT_PDF_TABLE_STYLE_ID = 'univerPrimaryPlainGrid'
export const DEFAULT_PDF_TABLE_STYLE_OPTIONS: Readonly<PdfTableThemeOptions> = Object.freeze({ bandRow: true })
export const PDF_TABLE_THEME_GROUPS = ['bestMatch', 'light', 'medium', 'minimal'] as const
export type PdfTableThemePresetGroup = typeof PDF_TABLE_THEME_GROUPS[number]
export interface PdfTableThemePreset { readonly id: string; readonly group: PdfTableThemePresetGroup }
export interface PdfTableThemeColorRamp {
  readonly strong: string
  readonly medium: string
  readonly subtle: string
  readonly subtleAlt: string
  readonly border?: string
}
export interface PdfTableThemePalette {
  readonly background: string
  readonly border: string
  readonly primary: string
  readonly primarySubtle: string
  readonly primarySubtleAlt: string
  readonly neutral?: PdfTableThemeColorRamp
  readonly blue?: PdfTableThemeColorRamp
  readonly cyan?: PdfTableThemeColorRamp
  readonly green?: PdfTableThemeColorRamp
  readonly orange?: PdfTableThemeColorRamp
  readonly purple?: PdfTableThemeColorRamp
  readonly pink?: PdfTableThemeColorRamp
}
export const PDF_TABLE_THEME_REGIONS = ['wholeTable', 'bandRow', 'bandCol', 'firstCol', 'lastCol', 'firstRow', 'lastRow'] as const
export type PdfTableThemeRegion = typeof PDF_TABLE_THEME_REGIONS[number]
export interface PdfTableThemeSnapshot extends Readonly<Partial<Record<PdfTableThemeRegion, PdfTableCellStyle>>> {
  readonly id: string
  readonly name: string
}

const ramp = (strong: string, medium: string, subtle: string, subtleAlt: string, border?: string): PdfTableThemeColorRamp =>
  Object.freeze({ strong, medium, subtle, subtleAlt, ...(border ? { border } : {}) })
export const DEFAULT_PDF_TABLE_THEME_PALETTE: Readonly<PdfTableThemePalette> = Object.freeze({
  background: '#ffffff', border: '#d0d7e2', primary: '#3f7ef7', primarySubtle: '#eef4ff', primarySubtleAlt: '#f7faff',
  neutral: ramp('#111827', '#e5e7eb', '#f3f4f6', '#f9fafb', '#d0d7e2'),
  blue: ramp('#2563eb', '#bfdbfe', '#eff6ff', '#dbeafe'), cyan: ramp('#0891b2', '#bae6fd', '#f0f9ff', '#e0f2fe'),
  green: ramp('#16a34a', '#dcfce7', '#f0fdf4', '#dcfce7'), orange: ramp('#ea580c', '#fed7aa', '#fff7ed', '#ffedd5'),
  purple: ramp('#9333ea', '#e9d5ff', '#faf5ff', '#f3e8ff'), pink: ramp('#db2777', '#fbcfe8', '#fdf2f8', '#fce7f3'),
})

/** Resolves the fixed PDF release's token paths and fallback order. */
export function resolvePdfTableThemePalette(getColorFromTheme?: ((token: string) => string | undefined) | null): Readonly<PdfTableThemePalette> {
  const defaults = DEFAULT_PDF_TABLE_THEME_PALETTE
  function color(paths: readonly string[], fallback: string): string {
    for (const path of paths) {
      const value = getColorFromTheme?.(path)
      if (typeof value === 'string' && value) return value
    }
    return fallback
  }
  function family(name: string, fallback: PdfTableThemeColorRamp): PdfTableThemeColorRamp {
    return ramp(color([`${name}.600`, `${name}.700`], fallback.strong),
      color([`${name}.100`, `${name}.200`, `${name}.50`], fallback.medium),
      color([`${name}.50`, `${name}.100`], fallback.subtle),
      color([`${name}.100`, `${name}.50`], fallback.subtleAlt),
      color(name === 'gray' ? ['gray.300', 'gray.200'] : [`${name}.600`], fallback.border ?? fallback.strong))
  }
  const neutral = family('gray', defaults.neutral!)
  return Object.freeze({ background: color(['bg.white'], defaults.background), border: neutral.border ?? defaults.border,
    primary: color(['primary.600'], defaults.primary), primarySubtle: color(['primary.50'], defaults.primarySubtle),
    primarySubtleAlt: color(['primary.100', 'primary.50'], defaults.primarySubtleAlt), neutral,
    blue: family('blue', defaults.blue!), cyan: family('cyan', defaults.cyan!), green: family('green', defaults.green!),
    orange: family('orange', defaults.orange!), purple: family('purple', defaults.purple!), pink: family('pink', defaults.pink!),
  })
}

const families = ['neutral', 'primary', 'blue', 'cyan', 'green', 'orange', 'purple', 'pink'] as const
type Family = typeof families[number]
type Variant = 'PlainGrid' | 'Header' | 'HeaderBandedRows' | 'StrongHeader' | 'LightPlainGrid' | 'LightHeader'
  | 'LightHeaderBandedRows' | 'MediumStrongHeader' | 'MediumFirstColumn' | 'MediumHeaderFirstColumn' | 'HorizontalLines' | 'SoftGrid'
interface Definition extends PdfTableThemePreset { readonly family: Family; readonly variant: Variant }
function definition(family: Family, variant: Variant, group: PdfTableThemePresetGroup): Definition {
  return Object.freeze({ id: `univer${family[0]!.toUpperCase()}${family.slice(1)}${variant}`, group, family, variant })
}
const definitions: readonly Definition[] = Object.freeze([
  definition('primary', 'PlainGrid', 'bestMatch'), definition('primary', 'Header', 'bestMatch'),
  definition('primary', 'HeaderBandedRows', 'bestMatch'), definition('neutral', 'PlainGrid', 'bestMatch'),
  definition('green', 'HeaderBandedRows', 'bestMatch'), definition('purple', 'StrongHeader', 'bestMatch'),
  ...families.flatMap(family => (['LightPlainGrid', 'LightHeader', 'LightHeaderBandedRows'] as const).map(variant => definition(family, variant, 'light'))),
  ...families.flatMap(family => (['MediumStrongHeader', 'MediumFirstColumn', 'MediumHeaderFirstColumn'] as const).map(variant => definition(family, variant, 'medium'))),
  ...families.map(family => definition(family, 'HorizontalLines', 'minimal')),
  definition('primary', 'SoftGrid', 'minimal'), definition('neutral', 'SoftGrid', 'minimal'),
])
export const DEFAULT_PDF_TABLE_THEME_PRESETS: readonly Readonly<PdfTableThemePreset>[] = Object.freeze(
  definitions.map(({ id, group }) => Object.freeze({ id, group })),
)
const definitionById = new Map(definitions.map(entry => [entry.id, entry]))
const familyNames: Record<Family, string> = { neutral: 'Neutral', primary: 'Primary', blue: 'Blue', cyan: 'Cyan', green: 'Green', orange: 'Orange', purple: 'Purple', pink: 'Pink' }
const variantNames: Record<Variant, string> = {
  PlainGrid: 'Plain Grid', Header: 'Header', HeaderBandedRows: 'Header Banded Rows', StrongHeader: 'Strong Header',
  LightPlainGrid: 'Light Plain Grid', LightHeader: 'Light Header', LightHeaderBandedRows: 'Light Header Banded Rows',
  MediumStrongHeader: 'Medium Header', MediumFirstColumn: 'Medium First Column', MediumHeaderFirstColumn: 'Medium Header First Column',
  HorizontalLines: 'Horizontal Lines', SoftGrid: 'Soft Grid',
}
export function pdfTableThemeName(id: string): string {
  const entry = definitionById.get(id)
  return entry ? `${familyNames[entry.family]} ${variantNames[entry.variant]}` : id
}
export function isPdfTableThemePreset(id: unknown): id is string { return typeof id === 'string' && definitionById.has(id) }

function checkedColor(color: string): string {
  if (typeof color !== 'string' || !/^#(?:[\da-f]{3}|[\da-f]{6})$/i.test(color)) throw new TypeError('Invalid PDF table theme palette color.')
  return color
}
function checkedRamp(value: PdfTableThemeColorRamp): PdfTableThemeColorRamp {
  return ramp(checkedColor(value.strong), checkedColor(value.medium), checkedColor(value.subtle), checkedColor(value.subtleAlt),
    value.border === undefined ? undefined : checkedColor(value.border))
}
/** Returns detached styles in PDF points. Author colors do not change with the UI theme. */
export function buildDefaultPdfTableThemes(palette: PdfTableThemePalette = DEFAULT_PDF_TABLE_THEME_PALETTE): Readonly<Record<string, PdfTableThemeSnapshot>> {
  const { background, primary, primarySubtle, primarySubtleAlt } = palette
  for (const color of [background, palette.border, primary, primarySubtle, primarySubtleAlt]) checkedColor(color)
  const colors = Object.fromEntries(families.map(family => [family, family === 'primary'
    ? ramp(primary, primarySubtleAlt, primarySubtle, primarySubtleAlt, primary)
    : checkedRamp(palette[family] ?? DEFAULT_PDF_TABLE_THEME_PALETTE[family]!)])) as Record<Family, PdfTableThemeColorRamp>
  const fill = (color: string): PdfTableCellStyle => Object.freeze({ fill: color })
  const whole = (color: string, horizontal: boolean): PdfTableCellStyle => {
    const stroke = Object.freeze({ color, width: .75 })
    return Object.freeze({ fill: background, borders: Object.freeze(horizontal ? { top: stroke, bottom: stroke } : { top: stroke, right: stroke, bottom: stroke, left: stroke }) })
  }
  const result: Record<string, PdfTableThemeSnapshot> = {}
  for (const entry of definitions) {
    const colorsForFamily = colors[entry.family], variant = entry.variant
    let border = colorsForFamily.border ?? colorsForFamily.strong
    if (variant.startsWith('Light')) border = colorsForFamily.subtleAlt
    else if (variant.startsWith('Medium') || variant === 'SoftGrid') border = colorsForFamily.medium
    const regions: Record<PdfTableThemeRegion, PdfTableCellStyle> = {
      wholeTable: whole(border, variant === 'HorizontalLines'),
      bandRow: fill(colorsForFamily.subtle), bandCol: fill(colorsForFamily.subtleAlt),
      firstCol: fill(colorsForFamily.subtleAlt), lastCol: fill(colorsForFamily.subtle),
      firstRow: fill(colorsForFamily.subtle), lastRow: fill(colorsForFamily.subtleAlt),
    }
    if (['HeaderBandedRows', 'StrongHeader', 'MediumStrongHeader', 'MediumHeaderFirstColumn'].includes(variant)) regions.firstRow = fill(colorsForFamily.medium)
    if (variant === 'LightHeaderBandedRows') regions.firstRow = fill(colorsForFamily.subtleAlt)
    if (variant === 'MediumFirstColumn') regions.firstCol = fill(colorsForFamily.medium)
    result[entry.id] = Object.freeze({ id: entry.id, name: pdfTableThemeName(entry.id), ...regions })
  }
  return Object.freeze(result)
}

/** Later regions override earlier regions; border patches retain unrelated sides. */
export function mergePdfTableCellStyle(current: PdfTableCellStyle | undefined, patch: PdfTableCellStyle): PdfTableCellStyle {
  const present = Object.fromEntries(Object.entries(patch).filter(([, value]) => value !== undefined))
  return { ...current, ...present,
    ...(patch.noFill ? { fill: undefined } : patch.fill !== undefined && current?.noFill ? { noFill: undefined } : {}),
    ...(patch.borders ? { borders: { ...current?.borders, ...patch.borders } } : {}) }
}
export function pdfTableThemeRegions(options: PdfTableThemeOptions, row: number, column: number, rowCount: number, columnCount: number): readonly PdfTableThemeRegion[] {
  const active = new Set<PdfTableThemeRegion>(['wholeTable'])
  if (options.firstRow && row === 0) active.add('firstRow')
  if (options.lastRow && row === rowCount - 1) active.add('lastRow')
  if (options.firstCol && column === 0) active.add('firstCol')
  if (options.lastCol && column === columnCount - 1) active.add('lastCol')
  if (options.bandRow && !(options.firstRow && row === 0 || options.lastRow && row === rowCount - 1)
    && (row - Number(!!options.firstRow)) % 2 === 0) active.add('bandRow')
  if (options.bandCol && !(options.firstCol && column === 0 || options.lastCol && column === columnCount - 1)
    && (column - Number(!!options.firstCol)) % 2 === 0) active.add('bandCol')
  return PDF_TABLE_THEME_REGIONS.filter(region => active.has(region))
}
const defaultThemes = buildDefaultPdfTableThemes()
/** Preview helper. Native Canvas and file appearance use the Rust table theme resolver. */
export function resolvePdfTableCellStyle(table: PdfTableContent, row: number, column: number,
  themes: Readonly<Record<string, PdfTableThemeSnapshot>> = defaultThemes): PdfTableCellStyle {
  if (!Number.isInteger(row) || !Number.isInteger(column) || row < 0 || column < 0 || row >= table.rowCount || column >= table.columnCount) {
    throw new RangeError('PDF table cell is outside the current table.')
  }
  const theme = table.theme?.snapshot ?? (table.theme?.styleId ? themes[table.theme.styleId] : undefined)
  let style: PdfTableCellStyle = {}
  for (const region of pdfTableThemeRegions(table.theme?.options ?? {}, row, column, table.rowCount, table.columnCount)) {
    const patch = theme?.[region]
    if (patch) style = mergePdfTableCellStyle(style, patch)
  }
  if (table.defaultCellStyle) style = mergePdfTableCellStyle(style, table.defaultCellStyle)
  return mergePdfTableCellStyle(style, table.cells[row * table.columnCount + column]!.style ?? {})
}
