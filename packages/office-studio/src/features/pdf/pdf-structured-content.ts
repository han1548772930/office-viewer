import { PdfStructuredType } from './pdf-kinds.ts'
import type { PdfAnnotationColor } from './pdf-annotation-model.ts'
import { DEFAULT_PDF_TABLE_STYLE_ID, DEFAULT_PDF_TABLE_STYLE_OPTIONS, PDF_TABLE_THEME_REGIONS, type PdfTableThemeSnapshot } from './pdf-table-theme.ts'
import { assertPdfControlData } from './pdf-control-data.ts'

export type PdfStructuredKind = typeof PdfStructuredType[keyof typeof PdfStructuredType]
const structuredKinds: readonly string[] = Object.values(PdfStructuredType)
export type PdfBlockAlignment = 'left' | 'center' | 'right' | 'justify'
export type PdfParagraphLineHeightMode = 'multiple' | 'exact'
export type PdfTextFill = string | readonly number[]
export type PdfTextBaseline = 'normal' | 'subscript' | 'superscript'
export const MAX_PDF_TEXT_RECORD_BYTES = 65_536
export const MAX_PDF_TEXT_RUNS = 4_096

export interface PdfParagraphStyle {
  readonly align?: PdfBlockAlignment
  /** Without a mode, an authored lineHeight retains the existing physical-point contract. */
  readonly lineHeightMode?: PdfParagraphLineHeightMode
  /** A font-size multiplier in multiple mode; physical PDF points in exact or legacy mode. */
  readonly lineHeight?: number
  /** Indents and paragraph spacing are signed physical PDF points; the inspector displays CSS px. */
  readonly indent?: number
  readonly firstLineIndent?: number
  readonly rightIndent?: number
  readonly spacingBefore?: number
  readonly spacingAfter?: number
}

export interface PdfBlockTextStyle {
  readonly fontFamily?: string
  readonly fontSize?: number
  /** Percentage from the PDF text state; omitted values inherit, with a 100% root fallback. */
  readonly horizontalScale?: number
  /** Additional space after each painted character, in physical PDF points. */
  readonly charSpacing?: number
  readonly fill?: PdfTextFill
  readonly bold?: boolean
  readonly italic?: boolean
  readonly underline?: boolean
  readonly strikeout?: boolean
  readonly baseline?: PdfTextBaseline
  /** An explicit null clears inherited text highlighting; cell fill is independent. */
  readonly textBackgroundColor?: PdfTextFill | null
}

/** UTF-16 half-open text range. Its style inherits the object, independently of the record default. */
export interface PdfTextRun {
  readonly start: number
  readonly end: number
  readonly textStyle?: PdfBlockTextStyle
}

export interface PdfParagraphBlockInput {
  readonly id?: string
  readonly text: string
  readonly style?: PdfParagraphStyle
  readonly textStyle?: PdfBlockTextStyle
  /** When present, runs continuously cover the complete nonempty text. */
  readonly textRuns?: readonly PdfTextRun[]
  /** Per-paragraph list membership. Null explicitly removes a containing list marker. */
  readonly list?: PdfTextListStyle | null
}

export interface PdfParagraphBlock extends PdfParagraphBlockInput {
  readonly id: string
}

export interface PdfParagraphContent {
  readonly kind: typeof PdfStructuredType.PARAGRAPH
  readonly blocks: readonly PdfParagraphBlock[]
}

export const PDF_LIST_PRESETS = ['unorderedDisc', 'unorderedCircle', 'unorderedSquare', 'unorderedDiamond', 'unorderedCheck', 'unorderedArrow',
  'orderedDecimalDot', 'orderedDecimalParen', 'orderedMultilevel', 'orderedAlpha', 'orderedNumberAlpha', 'orderedDecimalZero'] as const
export type PdfListPreset = typeof PDF_LIST_PRESETS[number]
export type PdfListKind = 'ordered' | 'unordered'
export interface PdfTextListStyle {
  readonly kind: PdfListKind
  readonly preset: PdfListPreset
  readonly level?: number
  readonly startNumber?: number
}
export interface PdfListItemInput {
  readonly id?: string
  readonly text: string
  readonly level?: number
  /** Ordinary paragraph within a list object; it has no marker and must have level zero. */
  readonly paragraph?: boolean
  readonly style?: PdfParagraphStyle
  readonly textStyle?: PdfBlockTextStyle
  readonly textRuns?: readonly PdfTextRun[]
  readonly list?: PdfTextListStyle | null
}
export interface PdfListItem extends PdfParagraphBlock {
  readonly level: number
  /** True after exiting the list; absent in existing snapshots and ordinary list items. */
  readonly paragraph?: boolean
}
export interface PdfListContent {
  readonly kind: typeof PdfStructuredType.LIST
  readonly listKind: PdfListKind
  readonly preset: PdfListPreset
  readonly startNumber: number
  readonly items: readonly PdfListItem[]
}

export interface PdfTableCellStroke { readonly color: PdfTextFill; readonly width: number }
/** Local cell typography. Text color stays in PdfTableCellStyle.fontColor. */
export type PdfTableCellTextStyle = Omit<PdfBlockTextStyle, 'fill'>
export interface PdfTableCellStyle extends PdfTableCellTextStyle {
  /** Suppress palette and inherited cell backgrounds. Omit to inherit. */
  readonly noFill?: boolean
  readonly fill?: PdfTextFill | { readonly color: PdfTextFill }
  readonly fontColor?: PdfTextFill
  readonly horizontalAlignment?: PdfBlockAlignment
  readonly verticalAlign?: 'top' | 'middle' | 'bottom'
  readonly padding?: Readonly<{ top: number; right: number; bottom: number; left: number }>
  readonly borders?: Readonly<Partial<Record<'top' | 'right' | 'bottom' | 'left', PdfTableCellStroke>>>
}
export interface PdfTableCell {
  readonly id: string
  readonly text: string
  readonly style?: PdfTableCellStyle
  readonly list?: PdfTextListStyle | null
}
export interface PdfTableThemeOptions {
  readonly firstRow?: boolean
  readonly firstCol?: boolean
  readonly lastRow?: boolean
  readonly lastCol?: boolean
  readonly bandRow?: boolean
  readonly bandCol?: boolean
}
export const PDF_TABLE_THEMES = ['plain', 'light', 'medium', 'dark'] as const
/** Open style identity; the four original palette IDs remain supported for existing files. */
export type PdfTableThemeId = string
export interface PdfTableTheme {
  readonly styleId?: PdfTableThemeId
  readonly options?: PdfTableThemeOptions
  /** Detached author theme retained by the native file, independent of UI or plugin lifetime. */
  readonly snapshot?: PdfTableThemeSnapshot
}
export interface PdfTableRange { readonly top: number; readonly left: number; readonly bottom: number; readonly right: number }
export interface PdfTableContent {
  readonly kind: typeof PdfStructuredType.TABLE
  readonly rowCount: number
  readonly columnCount: number
  readonly cells: readonly PdfTableCell[]
  readonly rowSizes: readonly number[]
  readonly columnSizes: readonly number[]
  readonly merges: readonly PdfTableRange[]
  readonly defaultCellStyle?: PdfTableCellStyle
  readonly theme?: PdfTableTheme
}

export type PdfStructuredContent = PdfParagraphContent | PdfListContent | PdfTableContent
export const MAX_PDF_PARAGRAPH_BLOCKS = 1024
export const MAX_PDF_TABLE_CELLS = 10_000
export const MAX_PDF_STRUCTURED_BYTES = 2 * 1024 * 1024
const MAX_POINTS = 14_400
const UTF8 = new TextEncoder()
const sides = ['top', 'right', 'bottom', 'left'] as const
const alignments = ['left', 'center', 'right', 'justify']
let nextRecordId = 0

export function pdfStructuredKind(kind: string): kind is PdfStructuredKind {
  return structuredKinds.includes(kind)
}

function number(value: number, min: number, max = MAX_POINTS): boolean {
  return Number.isFinite(value) && value >= min && value <= max
}

function label(value: unknown, limit: number): value is string {
  return typeof value === 'string' && value.length <= limit && UTF8.encode(value).length <= limit
}

export function pdfStructuredRgb(value: PdfTextFill): PdfAnnotationColor {
  if (typeof value === 'string') {
    if (!/^#(?:[\da-f]{3}|[\da-f]{6})$/i.test(value)) throw new TypeError('Invalid PDF text color.')
    const hex = value.length === 4 ? Array.from(value.slice(1), digit => digit + digit).join('') : value.slice(1)
    return Object.freeze([0, 2, 4].map(i => Number.parseInt(hex.slice(i, i + 2), 16) / 255) as [number, number, number])
  }
  if (!Array.isArray(value) || value.length !== 3 || ![...value].every(channel => number(channel, 0, 1))) throw new TypeError('Invalid PDF text color.')
  return Object.freeze([...value]) as PdfAnnotationColor
}

function normalizeBlockStyle(style: PdfParagraphStyle): PdfParagraphStyle {
  const { align, lineHeightMode, lineHeight, indent, firstLineIndent, rightIndent, spacingBefore, spacingAfter } = style
  if (align !== undefined && !alignments.includes(align)
    || lineHeightMode !== undefined && !['multiple', 'exact'].includes(lineHeightMode)
    || lineHeight !== undefined && (lineHeightMode === 'multiple'
      ? !Number.isFinite(lineHeight) || lineHeight <= 0 || lineHeight > 4 : !number(lineHeight, .001))
    || [indent, firstLineIndent, rightIndent, spacingBefore, spacingAfter].some(value => value !== undefined && !number(value, -MAX_POINTS))) {
    throw new TypeError('Invalid PDF paragraph layout.')
  }
  return Object.freeze({ align, lineHeight, indent, firstLineIndent, rightIndent, spacingBefore, spacingAfter,
    ...(lineHeightMode === undefined ? {} : { lineHeightMode }) })
}

function normalizeTextStyle(style: PdfBlockTextStyle): PdfBlockTextStyle {
  const { fontFamily, fontSize, horizontalScale, charSpacing, fill, bold, italic, underline, strikeout, baseline, textBackgroundColor } = style
  if (fontFamily !== undefined && (!label(fontFamily, 1024) || !fontFamily.trim())
    || fontSize !== undefined && !number(fontSize, 1, 288)
    || horizontalScale !== undefined && !Number.isFinite(horizontalScale)
    || charSpacing !== undefined && !Number.isFinite(charSpacing)
    || [bold, italic, underline, strikeout].some(value => value !== undefined && typeof value !== 'boolean')
    || baseline !== undefined && !['normal', 'subscript', 'superscript'].includes(baseline)) throw new TypeError('Invalid PDF paragraph text style.')
  return Object.freeze({ fontFamily, fontSize, fill: fill === undefined ? undefined : pdfStructuredRgb(fill), bold, italic, underline, strikeout,
    ...(horizontalScale === undefined ? {} : { horizontalScale }), ...(charSpacing === undefined ? {} : { charSpacing }),
    ...(baseline === undefined ? {} : { baseline }),
    ...(textBackgroundColor === undefined ? {} : { textBackgroundColor: textBackgroundColor === null ? null : pdfStructuredRgb(textBackgroundColor) }) })
}

/** Typed list semantics shared by paragraph frames, text boxes and table cells. */
export function normalizePdfTextListStyle(style: PdfTextListStyle | null): PdfTextListStyle | null {
  if (style === null) return null
  if (!style || typeof style !== 'object' || Array.isArray(style)
    || !['ordered', 'unordered'].includes(style.kind) || !PDF_LIST_PRESETS.includes(style.preset)
    || style.preset.startsWith('ordered') !== (style.kind === 'ordered')
    || style.level !== undefined && (!Number.isSafeInteger(style.level) || style.level < 0 || style.level > 8)
    || style.startNumber !== undefined && (!Number.isSafeInteger(style.startNumber) || style.startNumber < 1 || style.startNumber > 1_000_000
      || style.kind === 'unordered' && style.startNumber !== 1)) {
    throw new TypeError('Invalid PDF text list style.')
  }
  return Object.freeze({ kind: style.kind, preset: style.preset,
    ...(style.level === undefined ? {} : { level: style.level }), ...(style.startNumber === undefined ? {} : { startNumber: style.startNumber }) })
}

/** Validates full text coverage and canonicalizes adjacent equivalent style ranges. */
export function normalizePdfTextRuns(text: string, runs: readonly PdfTextRun[] | undefined): readonly PdfTextRun[] | undefined {
  if (runs === undefined) return undefined
  if (!Array.isArray(runs) || runs.length > MAX_PDF_TEXT_RUNS) throw new RangeError('Invalid PDF text run count.')
  let end = 0
  const normalized: PdfTextRun[] = []
  for (const run of runs) {
    if (!run || !Number.isSafeInteger(run.start) || !Number.isSafeInteger(run.end) || run.start !== end
      || run.end <= run.start || run.end > text.length
      || run.end < text.length && /[\uD800-\uDBFF]/u.test(text[run.end - 1]!) && /[\uDC00-\uDFFF]/u.test(text[run.end]!)) {
      throw new RangeError('Invalid PDF text run range.')
    }
    const textStyle = run.textStyle === undefined ? undefined : normalizeTextStyle(run.textStyle)
    const previous = normalized[normalized.length - 1]
    if (previous && JSON.stringify(previous.textStyle ?? {}) === JSON.stringify(textStyle ?? {})) {
      normalized[normalized.length - 1] = Object.freeze({ ...previous, end: run.end })
    } else normalized.push(Object.freeze({ start: run.start, end: run.end, textStyle }))
    end = run.end
  }
  if (end !== text.length) throw new RangeError('PDF text runs must cover the complete text.')
  return text ? Object.freeze(normalized) : undefined
}

function validateRecord(entry: { readonly id: string; readonly text: string }, ids: Set<string>): void {
  if (!entry || !label(entry.id, 256) || !entry.id.trim() || ids.has(entry.id) || !label(entry.text, MAX_PDF_TEXT_RECORD_BYTES)
    || /[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F-\u009F]/u.test(entry.text)) throw new TypeError('Invalid PDF text record.')
  ids.add(entry.id)
}

function normalizeBlock(block: PdfParagraphBlock, ids: Set<string>): PdfParagraphBlock {
  validateRecord(block, ids)
  return Object.freeze({ id: block.id, text: block.text, style: block.style && normalizeBlockStyle(block.style),
    textStyle: block.textStyle && normalizeTextStyle(block.textStyle),
    ...(block.list === undefined ? {} : { list: normalizePdfTextListStyle(block.list) }),
    ...(block.textRuns === undefined ? {} : { textRuns: normalizePdfTextRuns(block.text, block.textRuns) }) })
}

export function normalizeCellStyle(style: PdfTableCellStyle): PdfTableCellStyle {
  if (style.noFill !== undefined && typeof style.noFill !== 'boolean' || style.noFill && style.fill !== undefined) {
    throw new TypeError('Invalid PDF cell background.')
  }
  const { fill, fontColor, horizontalAlignment, verticalAlign, padding, borders,
    fontFamily, fontSize, horizontalScale, charSpacing, bold, italic, underline, strikeout, baseline, textBackgroundColor } = style
  // Share bounds and boolean validation with paragraph/list typography; cell fill is a background.
  const { fill: _fill, ...textStyle } = normalizeTextStyle({ fontFamily, fontSize, horizontalScale, charSpacing, bold, italic, underline, strikeout, baseline, textBackgroundColor })
  if (horizontalAlignment !== undefined && !alignments.includes(horizontalAlignment)
    || verticalAlign !== undefined && !['top', 'middle', 'bottom'].includes(verticalAlign)
    || padding !== undefined && !sides.every(side => number(padding[side], 0))) throw new TypeError('Invalid PDF table cell layout.')
  const background = fill && typeof fill === 'object' && 'color' in fill ? fill.color : fill
  const edges: Partial<Record<'top' | 'right' | 'bottom' | 'left', PdfTableCellStroke>> = {}
  for (const side of sides) {
    const edge = borders?.[side]
    if (!edge) continue
    if (!number(edge.width, 0, 72)) throw new TypeError('Invalid PDF table cell border width.')
    edges[side] = Object.freeze({ color: pdfStructuredRgb(edge.color), width: edge.width })
  }
  return Object.freeze({ ...textStyle, ...(style.noFill && { noFill: true }), fill: background === undefined ? undefined : pdfStructuredRgb(background),
    fontColor: fontColor === undefined ? undefined : pdfStructuredRgb(fontColor), horizontalAlignment, verticalAlign,
    padding: padding && Object.freeze({ ...padding }), borders: borders && Object.freeze(edges) })
}

/** Validates custom region styles before they enter history, Worker, or a file snapshot. */
export function normalizePdfTableTheme(theme: PdfTableTheme): PdfTableTheme {
  assertPdfControlData(theme)
  if (!theme || typeof theme !== 'object' || Array.isArray(theme)) throw new TypeError('Invalid PDF table theme.')
  const { styleId, options, snapshot } = theme
  if (styleId !== undefined && (!label(styleId, 256) || !styleId.trim())
    || options !== undefined && (!options || typeof options !== 'object' || Array.isArray(options)
      || Object.entries(options).some(([key, value]) => !['firstRow', 'firstCol', 'lastRow', 'lastCol', 'bandRow', 'bandCol'].includes(key) || typeof value !== 'boolean'))) {
    throw new TypeError('Invalid PDF table theme.')
  }
  let normalizedSnapshot: PdfTableThemeSnapshot | undefined
  if (snapshot !== undefined) {
    if (!snapshot || typeof snapshot !== 'object' || Array.isArray(snapshot) || !label(snapshot.id, 256) || !snapshot.id.trim()
      || !label(snapshot.name, 1024) || styleId !== undefined && styleId !== snapshot.id
      || Object.keys(snapshot).some(key => key !== 'id' && key !== 'name' && !PDF_TABLE_THEME_REGIONS.some(region => region === key))) {
      throw new TypeError('Invalid PDF table theme snapshot.')
    }
    const regions = Object.fromEntries(PDF_TABLE_THEME_REGIONS.flatMap(region => {
      const style = snapshot[region]
      if (style === undefined) return []
      if (!style || typeof style !== 'object' || Array.isArray(style)) throw new TypeError('Invalid PDF table theme region.')
      return [[region, normalizeCellStyle(style)]]
    }))
    normalizedSnapshot = Object.freeze({ id: snapshot.id, name: snapshot.name, ...regions })
  }
  return Object.freeze({ styleId, options: options && Object.freeze({ ...options }),
    ...(normalizedSnapshot ? { snapshot: normalizedSnapshot } : {}) })
}

export function pdfTableSize(rowCount: number, columnCount: number): number {
  if (![rowCount, columnCount].every(value => Number.isSafeInteger(value) && value > 0) || rowCount * columnCount > MAX_PDF_TABLE_CELLS) {
    throw new RangeError('PDF table requires positive dimensions and at most 10000 cells.')
  }
  return rowCount * columnCount
}

function normalizeTable(body: PdfTableContent, ids: Set<string>): PdfTableContent {
  const { rowCount, columnCount, rowSizes, columnSizes } = body
  const size = pdfTableSize(rowCount, columnCount)
  if (!Array.isArray(body.cells) || body.cells.length !== size || !Array.isArray(body.merges)
    || !Array.isArray(rowSizes) || rowSizes.length !== rowCount || !Array.isArray(columnSizes) || columnSizes.length !== columnCount
    || ![...rowSizes, ...columnSizes].every(value => number(value, .001))) throw new TypeError('Invalid PDF table geometry.')
  const cells = Array.from(body.cells, cell => {
    validateRecord(cell, ids)
    return Object.freeze({ id: cell.id, text: cell.text, style: cell.style && normalizeCellStyle(cell.style),
      ...(cell.list === undefined ? {} : { list: normalizePdfTextListStyle(cell.list) }) })
  })
  const owned = new Uint8Array(size)
  const merges = Array.from(body.merges, merge => {
    const { top, left, bottom, right } = merge
    if (!Number.isInteger(top) || !Number.isInteger(left) || !Number.isInteger(bottom) || !Number.isInteger(right)
      || top < 0 || left < 0 || bottom >= rowCount || right >= columnCount || top > bottom || left > right || top === bottom && left === right) {
      throw new RangeError('Invalid PDF table merge range.')
    }
    for (let row = top; row <= bottom; row++) for (let column = left; column <= right; column++) {
      const index = row * columnCount + column
      if (owned[index]) throw new RangeError('Overlapping PDF table merge ranges.')
      owned[index] = 1
    }
    return Object.freeze({ top, left, bottom, right })
  })
  return Object.freeze({ kind: PdfStructuredType.TABLE, rowCount, columnCount, cells: Object.freeze(cells), rowSizes: Object.freeze([...rowSizes]),
    columnSizes: Object.freeze([...columnSizes]), merges: Object.freeze(merges),
    ...(body.defaultCellStyle === undefined ? {} : { defaultCellStyle: normalizeCellStyle(body.defaultCellStyle) }),
    theme: body.theme === undefined ? undefined : normalizePdfTableTheme(body.theme) })
}

export function normalizePdfStructuredContent(body: PdfStructuredContent): PdfStructuredContent {
  if (!body || typeof body !== 'object') throw new TypeError('Invalid PDF structured content.')
  const ids = new Set<string>()
  let result: PdfStructuredContent
  if (body.kind === PdfStructuredType.PARAGRAPH) {
    if (!Array.isArray(body.blocks) || body.blocks.length > MAX_PDF_PARAGRAPH_BLOCKS) throw new RangeError('PDF paragraph block limit exceeded.')
    result = Object.freeze({ kind: PdfStructuredType.PARAGRAPH, blocks: Object.freeze(Array.from(body.blocks, block => normalizeBlock(block, ids))) })
  } else if (body.kind === PdfStructuredType.LIST) {
    if (!Array.isArray(body.items) || body.items.length > MAX_PDF_PARAGRAPH_BLOCKS || !PDF_LIST_PRESETS.includes(body.preset)
      || !['ordered', 'unordered'].includes(body.listKind) || body.listKind !== (body.preset.startsWith('ordered') ? 'ordered' : 'unordered')
      || !Number.isSafeInteger(body.startNumber) || body.startNumber < 1 || body.startNumber > 1_000_000 || body.listKind === 'unordered' && body.startNumber !== 1) {
      throw new TypeError('Invalid PDF semantic list.')
    }
    let previous = -1
    const items = Array.from(body.items, item => {
      const level = item.level
      if (item.paragraph !== undefined && typeof item.paragraph !== 'boolean') throw new TypeError('Invalid PDF list paragraph marker.')
      if (item.paragraph && level !== 0) throw new RangeError('An ordinary PDF paragraph must have level zero.')
      if (!Number.isInteger(level) || level < 0 || level > 8 || level > previous + 1) throw new RangeError('PDF list item requires a preceding parent.')
      previous = item.paragraph ? -1 : level
      return Object.freeze({ ...normalizeBlock(item, ids), level, ...(item.paragraph ? { paragraph: true } : {}) })
    })
    result = Object.freeze({ kind: PdfStructuredType.LIST, listKind: body.listKind, preset: body.preset, startNumber: body.startNumber, items: Object.freeze(items) })
  } else if (body.kind === PdfStructuredType.TABLE) result = normalizeTable(body, ids)
  else throw new TypeError('Unknown PDF structured content kind.')
  if (pdfStructuredBytes(result) > MAX_PDF_STRUCTURED_BYTES) throw new RangeError('PDF structured content budget exceeded.')
  return result
}

export function pdfStructuredBytes(body: PdfStructuredContent): number { return UTF8.encode(JSON.stringify(body)).length }

/** Univer PDF 1.6.3 insertion uses 4.5 PDF points; legacy omitted padding remains three points. */
export function newPdfTableCellStyle(style?: PdfTableCellStyle): PdfTableCellStyle {
  return { ...style, padding: style?.padding ?? { top: 4.5, right: 4.5, bottom: 4.5, left: 4.5 } }
}

export function newPdfTable(rowCount: number, columnCount: number, texts: readonly string[] = [], style?: PdfTableCellStyle): PdfTableContent {
  const count = pdfTableSize(rowCount, columnCount)
  if (!Array.isArray(texts) || texts.length > count) throw new RangeError('Invalid PDF table cell text count.')
  return { kind: PdfStructuredType.TABLE, rowCount, columnCount, cells: Array.from({ length: count }, (_, i) => ({ id: `cell-${i + 1}`, text: texts[i] ?? '', style: newPdfTableCellStyle(style) })),
    rowSizes: Array.from({ length: rowCount }, () => 1), columnSizes: Array.from({ length: columnCount }, () => 1), merges: [],
    theme: { styleId: DEFAULT_PDF_TABLE_STYLE_ID, options: { ...DEFAULT_PDF_TABLE_STYLE_OPTIONS } } }
}

export function defaultPdfStructuredContent(kind: PdfStructuredKind): PdfStructuredContent {
  if (kind === PdfStructuredType.TABLE) return newPdfTable(2, 2)
  if (kind === PdfStructuredType.LIST) return { kind: PdfStructuredType.LIST, listKind: 'unordered', preset: 'unorderedDisc', startNumber: 1, items: [{ id: 'item-1', text: '', level: 0 }] }
  return { kind: PdfStructuredType.PARAGRAPH, blocks: [{ id: 'paragraph-1', text: '' }] }
}

export function nextPdfRecordId(prefix: string, records: readonly { id: string }[]): string {
  const ids = new Set(records.map(record => record.id))
  return claimPdfRecordId(prefix, ids)
}

export function claimPdfRecordId(prefix: string, used: ReadonlySet<string>): string {
  let id: string
  do { id = `${prefix}-${++nextRecordId}` } while (used.has(id))
  return id
}
