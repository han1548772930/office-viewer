import { normalizeContentObject, type PdfContentObject, type PdfContentObjectInput } from './pdf-content-object-model.ts'
import { normalizePdfWordArt } from './pdf-word-art.ts'
import { pdfTextRecordStyleAt, validatePdfTextRecordSelection } from './pdf-structured-records.ts'
import { pdfStructuredRgb, type PdfBlockTextStyle, type PdfParagraphStyle, type PdfStructuredContent, type PdfTableCellStyle } from './pdf-structured-content.ts'
import { pdfTableRangeAtCell } from './pdf-table-structure.ts'
import type { PdfContentRecordLayout } from './pdf-native-client.ts'
import type { PdfTextFormattingSelection } from './pdf-text-formatting.ts'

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
}

function formattingGroup({ kind, wordArt }: PdfContentObject): FormatGroup | undefined {
  if (wordArt) return 'wordArt'
  if (kind === 'text' || kind === 'paragraph' || kind === 'list') return 'text'
  if (kind === 'table') return 'table'
  if (kind === 'rectangle' || kind === 'ellipse') return 'shape'
  if (kind === 'line' || kind === 'divider') return kind
}

export function canFormatPdfObject(object: PdfContentObject): boolean { return formattingGroup(object) !== undefined }

/** Capture appearance independently of placement and authored contents. */
export function pdfObjectFormatting(object: PdfContentObject, selection: PdfObjectFormattingSelection = {}): PdfObjectFormatting | undefined {
  const group = formattingGroup(object)
  if (!group) return undefined
  const { fill, stroke, lineWidth, fontName, fontSize, bold, italic, underline, strikeout, textColor, alignment, wrap, direction, dividerStyle, wordArt } = object
  const frame = { fill, stroke, lineWidth }
  const body = selection.body ?? object.body
  if (group === 'table' && body?.kind === 'table') {
    const index = selection.recordId === undefined ? 0 : body.cells.findIndex(cell => cell.id === selection.recordId)
    if (index < 0) throw new RangeError('PDF formatting cell no longer exists.')
    const range = pdfTableRangeAtCell(body, { row: Math.floor(index / body.columnCount), column: index % body.columnCount })
    const cell = body.cells[range.top * body.columnCount + range.left]!
    const layout = selection.tableLayout?.find(record => record.id === cell.id)
    if (!layout?.fill || !layout.textColor) throw new RangeError('PDF table formatting requires current native cell colors.')
    return { group, patch: {}, cellStyle: { ...cell.style, fill: layout.fill, fontColor: layout.textColor,
      fontFamily: cell.style?.fontFamily ?? fontName, fontSize: cell.style?.fontSize ?? fontSize,
      bold: cell.style?.bold ?? bold, italic: cell.style?.italic ?? italic,
      underline: cell.style?.underline ?? underline ?? false, strikeout: cell.style?.strikeout ?? strikeout ?? false,
      horizontalAlignment: cell.style?.horizontalAlignment ?? alignment } }
  }
  const patch = group === 'text' || group === 'wordArt' ? { ...frame, fontName, fontSize, bold, italic, textColor, alignment, wrap, direction, wordArt }
    : group === 'divider' ? { stroke, lineWidth, dividerStyle } : frame
  if (group !== 'text') return { group, patch }
  const records = body?.kind === 'paragraph' ? body.blocks : body?.kind === 'list' ? body.items : undefined
  const record = selection.recordId ? records?.find(record => record.id === selection.recordId) : records?.[0]
  const start = selection.start ?? 0, end = selection.end ?? start
  if (selection.recordId !== undefined && !record) throw new RangeError('PDF formatting record no longer exists.')
  if (record) validatePdfTextRecordSelection(record.text, start, end)
  const local = { ...(record && pdfTextRecordStyleAt(record, start, start === end ? 'backward' : 'forward')),
    ...(start === end ? selection.insertionStyle : undefined) }
  const textStyle = { fontFamily: local?.fontFamily ?? fontName, fontSize: local?.fontSize ?? fontSize,
    bold: local?.bold ?? bold, italic: local?.italic ?? italic, fill: local?.fill ?? textColor,
    underline: local?.underline ?? underline ?? false, strikeout: local?.strikeout ?? strikeout ?? false }
  return { group, patch: { ...patch, fontName: textStyle.fontFamily, fontSize: textStyle.fontSize,
    bold: textStyle.bold, italic: textStyle.italic, underline: textStyle.underline, strikeout: textStyle.strikeout,
    textColor: pdfStructuredRgb(textStyle.fill), alignment: record?.style?.align ?? alignment }, textStyle,
    paragraphStyle: { ...record?.style, align: record?.style?.align ?? alignment } }
}

export function pdfFormattingPatch(format: PdfObjectFormatting, target: PdfContentObject, recordId?: string): Readonly<Partial<PdfContentObjectInput>> | undefined {
  if (formattingGroup(target) !== format.group) return undefined
  if (format.group === 'table' && target.body?.kind === 'table' && format.cellStyle) {
    const id = tableAnchorId(target.body, recordId)
    return { body: { ...target.body, cells: target.body.cells.map(cell => cell.id === id ? { ...cell, style: format.cellStyle } : cell) } }
  }
  if (!target.body || format.group !== 'text') return format.patch
  return { ...format.patch, body: replaceRecordFormatting(target.body, format.textStyle, format.paragraphStyle) }
}

function tableAnchorId(body: Extract<PdfStructuredContent, { kind: 'table' }>, recordId?: string): string {
  const index = recordId === undefined ? 0 : body.cells.findIndex(cell => cell.id === recordId)
  if (index < 0) throw new RangeError('PDF formatting cell no longer exists.')
  const range = pdfTableRangeAtCell(body, { row: Math.floor(index / body.columnCount), column: index % body.columnCount })
  return body.cells[range.top * body.columnCount + range.left]!.id
}

function replaceRecordFormatting(body: PdfStructuredContent, textStyle?: PdfBlockTextStyle, style?: PdfParagraphStyle): PdfStructuredContent {
  const format = <T extends { textStyle?: PdfBlockTextStyle; textRuns?: unknown; style?: PdfParagraphStyle }>(record: T): T =>
    ({ ...record, textStyle, textRuns: undefined, style })
  if (body.kind === 'paragraph') return { ...body, blocks: body.blocks.map(format) }
  if (body.kind === 'list') return { ...body, items: body.items.map(format) }
  return body
}

export function pdfClearFormattingPatch(object: PdfContentObject, recordId?: string): Readonly<Partial<PdfContentObjectInput>> | undefined {
  if (!formattingGroup(object)) return undefined
  if (object.body?.kind === 'table') {
    const id = tableAnchorId(object.body, recordId)
    return { body: { ...object.body, cells: object.body.cells.map(cell => cell.id === id ? { ...cell, style: undefined } : cell) } }
  }
  const defaults = normalizeContentObject({
    ...object, fill: undefined, stroke: undefined, lineWidth: undefined, dividerStyle: undefined,
    fontName: undefined, fontSize: undefined, bold: undefined, italic: undefined, underline: undefined, strikeout: undefined, textColor: undefined,
    alignment: undefined, wrap: undefined, direction: undefined,
    wordArt: object.wordArt && normalizePdfWordArt({ preset: object.wordArt.preset }),
  })
  const patch = pdfObjectFormatting({ ...defaults, body: undefined, id: object.id, basisRotation: object.basisRotation })?.patch
  return patch && object.body ? { ...patch, body: replaceRecordFormatting(object.body) } : patch
}
