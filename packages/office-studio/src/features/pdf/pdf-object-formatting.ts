import { PdfObjectKind } from './pdf-kinds.ts'
import { mergePdfTableCellStyle } from './pdf-table-theme.ts'
import { normalizeContentObject, type PdfContentObject, type PdfContentObjectInput } from './pdf-content-object-model.ts'
import { normalizePdfWordArt } from './pdf-word-art.ts'
import { pdfTextRecordStyleAt, validatePdfTextRecordSelection } from './pdf-structured-records.ts'
import { pdfStructuredRgb, type PdfBlockTextStyle, type PdfParagraphStyle, type PdfStructuredContent, type PdfTableCellStyle, type PdfTextListStyle } from './pdf-structured-content.ts'
import { pdfTableRangeAtCell } from './pdf-table-structure.ts'
import type { PdfContentRecordLayout } from './pdf-native-client.ts'
import { pdfTextRecordListStyle, type PdfTextFormattingSelection } from './pdf-text-formatting.ts'
import { pdfTextBoxContent } from './pdf-text-box-content.ts'

type FormatGroup = 'text' | 'table' | 'shape' | 'line' | 'divider' | 'wordArt'
export interface PdfObjectFormattingSelection extends PdfTextFormattingSelection {
  readonly insertionStyle?: PdfBlockTextStyle
  /** Native resolved table colors; the frontend does not maintain another theme palette. */
  readonly tableLayout?: readonly PdfContentRecordLayout[]
}
export interface PdfObjectFormatting {
  readonly group: FormatGroup
  readonly patch: Readonly<Partial<PdfContentObjectInput>>
  readonly textStyle?: PdfBlockTextStyle
  readonly paragraphStyle?: PdfParagraphStyle
  readonly cellStyle?: PdfTableCellStyle
  readonly listStyle?: PdfTextListStyle | null
}

function formattingGroup({ kind, wordArt }: PdfContentObject): FormatGroup | undefined {
  if (wordArt) return 'wordArt'
  if (kind === PdfObjectKind.TEXT || kind === PdfObjectKind.PARAGRAPH || kind === PdfObjectKind.LIST) return 'text'
  if (kind === PdfObjectKind.TABLE) return 'table'
  if (kind === PdfObjectKind.RECTANGLE || kind === PdfObjectKind.ELLIPSE) return 'shape'
  if (kind === PdfObjectKind.LINE || kind === PdfObjectKind.DIVIDER) return kind
}

export function canFormatPdfObject(object: PdfContentObject): boolean { return formattingGroup(object) !== undefined }

/** Capture appearance independently of placement and authored contents. */
export function pdfObjectFormatting(object: PdfContentObject, selection: PdfObjectFormattingSelection = {}): PdfObjectFormatting | undefined {
  const group = formattingGroup(object)
  if (!group) return undefined
  const { fill, stroke, lineWidth, fontName, fontSize, bold, italic, underline, strikeout, textColor, alignment, wrap, direction, dividerStyle, wordArt } = object
  const baseline = object.baseline ?? 'normal', textBackgroundColor = object.textBackgroundColor ?? null
  const horizontalScale = object.horizontalScale ?? 100, charSpacing = object.charSpacing ?? 0
  const frame = { fill, stroke, lineWidth }
  const body = selection.body ?? object.body
  if (group === 'table' && body?.kind === PdfObjectKind.TABLE) {
    const index = selection.recordId === undefined ? 0 : body.cells.findIndex(cell => cell.id === selection.recordId)
    if (index < 0) throw new RangeError('PDF formatting cell no longer exists.')
    const range = pdfTableRangeAtCell(body, { row: Math.floor(index / body.columnCount), column: index % body.columnCount })
    const cell = body.cells[range.top * body.columnCount + range.left]!
    const layout = selection.tableLayout?.find(record => record.id === cell.id)
    if (!layout?.textColor || !layout.fill && !layout.cellStyle?.noFill) throw new RangeError('PDF table formatting requires current native cell colors.')
    if (layout.cellStyle) {
      return { group, patch: {}, listStyle: cell.list ?? null, cellStyle: { ...layout.cellStyle,
        fill: layout.fill ?? undefined, fontColor: layout.textColor } }
    }
    const native = layout.textRuns?.[0]
    const local = mergePdfTableCellStyle(body.defaultCellStyle, cell.style ?? {})
    return { group, patch: {}, listStyle: cell.list ?? null, cellStyle: { ...cell.style, fill: layout.fill ?? undefined, fontColor: layout.textColor,
      fontFamily: local.fontFamily ?? fontName, fontSize: local.fontSize ?? fontSize,
      horizontalScale: native?.horizontalScale ?? local.horizontalScale ?? horizontalScale,
      charSpacing: native?.charSpacing ?? local.charSpacing ?? charSpacing,
      bold: local.bold ?? bold, italic: local.italic ?? italic,
      underline: local.underline ?? underline ?? false, strikeout: local.strikeout ?? strikeout ?? false,
      baseline: native?.baseline ?? local.baseline ?? baseline,
      textBackgroundColor: native?.textBackgroundColor ?? (local.textBackgroundColor === undefined ? textBackgroundColor : local.textBackgroundColor),
      horizontalAlignment: local.horizontalAlignment ?? alignment } }
  }
  const patch = group === 'text' || group === 'wordArt' ? { ...frame, fontName, fontSize,
    ...(group === 'text' ? { horizontalScale, charSpacing } : {}), bold, italic, textColor, baseline, textBackgroundColor, alignment, wrap, direction, wordArt }
    : group === 'divider' ? { stroke, lineWidth, dividerStyle } : frame
  if (group !== 'text') return { group, patch }
  const records = body?.kind === PdfObjectKind.PARAGRAPH ? body.blocks : body?.kind === PdfObjectKind.LIST ? body.items : undefined
  const record = selection.recordId ? records?.find(record => record.id === selection.recordId) : records?.[0]
  const start = selection.start ?? 0, end = selection.end ?? start
  if (selection.recordId !== undefined && !record) throw new RangeError('PDF formatting record no longer exists.')
  if (record) validatePdfTextRecordSelection(record.text, start, end)
  const local = { ...(record && pdfTextRecordStyleAt(record, start, start === end ? 'backward' : 'forward')),
    ...(start === end ? selection.insertionStyle : undefined) }
  const textStyle = { fontFamily: local?.fontFamily ?? fontName, fontSize: local?.fontSize ?? fontSize,
    horizontalScale: local?.horizontalScale ?? horizontalScale, charSpacing: local?.charSpacing ?? charSpacing,
    bold: local?.bold ?? bold, italic: local?.italic ?? italic, fill: local?.fill ?? textColor,
    underline: local?.underline ?? underline ?? false, strikeout: local?.strikeout ?? strikeout ?? false }
  const resolved = { ...textStyle, baseline: local?.baseline ?? baseline,
    textBackgroundColor: local?.textBackgroundColor === undefined ? textBackgroundColor : local.textBackgroundColor }
  return { group, patch: { ...patch, fontName: textStyle.fontFamily, fontSize: textStyle.fontSize,
    horizontalScale: textStyle.horizontalScale, charSpacing: textStyle.charSpacing,
    bold: textStyle.bold, italic: textStyle.italic, underline: textStyle.underline, strikeout: textStyle.strikeout,
    textColor: pdfStructuredRgb(textStyle.fill), baseline: resolved.baseline,
    textBackgroundColor: resolved.textBackgroundColor === null ? null : pdfStructuredRgb(resolved.textBackgroundColor),
    alignment: record?.style?.align ?? alignment }, textStyle: resolved,
    listStyle: record && body ? pdfTextRecordListStyle(body, record.id) : null,
    paragraphStyle: { ...record?.style, align: record?.style?.align ?? alignment } }
}

export function pdfFormattingPatch(format: PdfObjectFormatting, target: PdfContentObject, recordId?: string): Readonly<Partial<PdfContentObjectInput>> | undefined {
  if (formattingGroup(target) !== format.group) return undefined
  if (format.group === 'table' && target.body?.kind === PdfObjectKind.TABLE && format.cellStyle) {
    const id = tableAnchorId(target.body, recordId)
    return { body: { ...target.body, cells: target.body.cells.map(cell => cell.id === id ? { ...cell, style: format.cellStyle,
      ...(format.listStyle === undefined ? {} : { list: format.listStyle }) } : cell) } }
  }
  if (format.group !== 'text') return format.patch
  const body = target.body ?? (target.kind === PdfObjectKind.TEXT && format.listStyle
    ? pdfTextBoxContent(target.text) : undefined)
  return body ? { ...format.patch, body: replaceRecordFormatting(body, format.textStyle, format.paragraphStyle, format.listStyle) } : format.patch
}

function tableAnchorId(body: Extract<PdfStructuredContent, { kind: 'table' }>, recordId?: string): string {
  const index = recordId === undefined ? 0 : body.cells.findIndex(cell => cell.id === recordId)
  if (index < 0) throw new RangeError('PDF formatting cell no longer exists.')
  const range = pdfTableRangeAtCell(body, { row: Math.floor(index / body.columnCount), column: index % body.columnCount })
  return body.cells[range.top * body.columnCount + range.left]!.id
}

function replaceRecordFormatting(body: PdfStructuredContent, textStyle?: PdfBlockTextStyle, style?: PdfParagraphStyle, list?: PdfTextListStyle | null): PdfStructuredContent {
  const format = <T extends { textStyle?: PdfBlockTextStyle; textRuns?: unknown; style?: PdfParagraphStyle }>(record: T): T =>
    ({ ...record, textStyle, textRuns: undefined, style, ...(list === undefined ? {} : { list }) })
  if (body.kind === PdfObjectKind.PARAGRAPH) return { ...body, blocks: body.blocks.map(format) }
  if (body.kind === PdfObjectKind.LIST) return { ...body, items: body.items.map(record => {
    const next = format(record)
    return list ? { ...next, paragraph: undefined, list: { ...list, level: record.level } } : next
  }) }
  return body
}

export function pdfClearFormattingPatch(object: PdfContentObject, recordId?: string): Readonly<Partial<PdfContentObjectInput>> | undefined {
  if (!formattingGroup(object)) return undefined
  if (object.body?.kind === PdfObjectKind.TABLE) {
    const id = tableAnchorId(object.body, recordId)
    return { body: { ...object.body, cells: object.body.cells.map(cell => cell.id === id ? { ...cell, style: undefined } : cell) } }
  }
  const defaults = normalizeContentObject({
    ...object, fill: undefined, stroke: undefined, lineWidth: undefined, dividerStyle: undefined,
    fontName: undefined, fontSize: undefined, bold: undefined, italic: undefined, underline: undefined, strikeout: undefined, textColor: undefined,
    baseline: undefined, textBackgroundColor: undefined,
    horizontalScale: undefined, charSpacing: undefined,
    alignment: undefined, wrap: undefined, direction: undefined,
    wordArt: object.wordArt && normalizePdfWordArt({ preset: object.wordArt.preset }),
  })
  const patch = pdfObjectFormatting({ ...defaults, body: undefined, id: object.id, basisRotation: object.basisRotation })?.patch
  return patch && object.body ? { ...patch, body: replaceRecordFormatting(object.body) } : patch
}
