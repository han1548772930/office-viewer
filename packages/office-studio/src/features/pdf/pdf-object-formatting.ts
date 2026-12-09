import { normalizeContentObject, type PdfContentObject, type PdfContentObjectInput } from './pdf-content-object-model.ts'
import { normalizePdfWordArt } from './pdf-word-art.ts'
import { pdfTextRecordStyleAt } from './pdf-structured-records.ts'
import { pdfStructuredRgb, type PdfBlockTextStyle, type PdfParagraphStyle, type PdfStructuredContent } from './pdf-structured-content.ts'
import type { PdfTextFormattingSelection } from './pdf-text-formatting.ts'

type FormatGroup = 'text' | 'shape' | 'line' | 'divider' | 'wordArt'
export interface PdfObjectFormatting {
  readonly group: FormatGroup
  readonly patch: Readonly<Partial<PdfContentObjectInput>>
  readonly textStyle?: PdfBlockTextStyle
  readonly paragraphStyle?: PdfParagraphStyle
}

function formattingGroup({ kind, wordArt }: PdfContentObject): FormatGroup | undefined {
  if (wordArt) return 'wordArt'
  if (kind === 'text' || kind === 'paragraph' || kind === 'list') return 'text'
  if (kind === 'rectangle' || kind === 'ellipse') return 'shape'
  if (kind === 'line' || kind === 'divider') return kind
}

/** Capture appearance independently of placement and authored contents. */
export function pdfObjectFormatting(object: PdfContentObject, selection: PdfTextFormattingSelection = {}): PdfObjectFormatting | undefined {
  const group = formattingGroup(object)
  if (!group) return undefined
  const { fill, stroke, lineWidth, fontName, fontSize, bold, italic, textColor, alignment, wrap, direction, dividerStyle, wordArt } = object
  const frame = { fill, stroke, lineWidth }
  const patch = group === 'text' || group === 'wordArt' ? { ...frame, fontName, fontSize, bold, italic, textColor, alignment, wrap, direction, wordArt }
    : group === 'divider' ? { stroke, lineWidth, dividerStyle } : frame
  if (group !== 'text') return { group, patch }
  const body = selection.body ?? object.body
  const records = body?.kind === 'paragraph' ? body.blocks : body?.kind === 'list' ? body.items : undefined
  const record = selection.recordId ? records?.find(record => record.id === selection.recordId) : records?.[0]
  const start = selection.start ?? 0, end = selection.end ?? start
  const local = record && pdfTextRecordStyleAt(record, start, start === end ? 'backward' : 'forward')
  const textStyle = { fontFamily: local?.fontFamily ?? fontName, fontSize: local?.fontSize ?? fontSize,
    bold: local?.bold ?? bold, italic: local?.italic ?? italic, fill: local?.fill ?? textColor,
    underline: local?.underline ?? false, strikeout: local?.strikeout ?? false }
  return { group, patch: { ...patch, fontName: textStyle.fontFamily, fontSize: textStyle.fontSize,
    bold: textStyle.bold, italic: textStyle.italic, textColor: pdfStructuredRgb(textStyle.fill), alignment: record?.style?.align ?? alignment }, textStyle,
    paragraphStyle: { ...record?.style, align: record?.style?.align ?? alignment } }
}

export function pdfFormattingPatch(format: PdfObjectFormatting, target: PdfContentObject): Readonly<Partial<PdfContentObjectInput>> | undefined {
  if (formattingGroup(target) !== format.group) return undefined
  if (!target.body || format.group !== 'text') return format.patch
  return { ...format.patch, body: replaceRecordFormatting(target.body, format.textStyle, format.paragraphStyle) }
}

function replaceRecordFormatting(body: PdfStructuredContent, textStyle?: PdfBlockTextStyle, style?: PdfParagraphStyle): PdfStructuredContent {
  const format = <T extends { textStyle?: PdfBlockTextStyle; textRuns?: unknown; style?: PdfParagraphStyle }>(record: T): T =>
    ({ ...record, textStyle, textRuns: undefined, style })
  if (body.kind === 'paragraph') return { ...body, blocks: body.blocks.map(format) }
  if (body.kind === 'list') return { ...body, items: body.items.map(format) }
  return body
}

export function pdfClearFormattingPatch(object: PdfContentObject): Readonly<Partial<PdfContentObjectInput>> | undefined {
  if (!formattingGroup(object)) return undefined
  const defaults = normalizeContentObject({
    ...object, fill: undefined, stroke: undefined, lineWidth: undefined, dividerStyle: undefined,
    fontName: undefined, fontSize: undefined, bold: undefined, italic: undefined, textColor: undefined,
    alignment: undefined, wrap: undefined, direction: undefined,
    wordArt: object.wordArt && normalizePdfWordArt({ preset: object.wordArt.preset }),
  })
  const patch = pdfObjectFormatting({ ...defaults, body: undefined, id: object.id, basisRotation: object.basisRotation })?.patch
  return patch && object.body ? { ...patch, body: replaceRecordFormatting(object.body) } : patch
}
