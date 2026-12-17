import { PdfObjectKind } from '../../features/pdf/pdf-kinds.ts'
import { mergePdfTableCellStyle } from '../../features/pdf/pdf-table-theme.ts'
import type { PdfContentObject } from '../../api/pdf-facade.ts'
import type { PdfStructuredContent } from '../../features/pdf/pdf-structured-content.ts'
import { normalizePdfStructuredContent, pdfStructuredRgb } from '../../features/pdf/pdf-structured-content.ts'
import { pdfTextRecordStyleAt, replacePdfTextRecordRange, updatePdfTextRecord } from '../../features/pdf/pdf-structured-records.ts'
import type { PdfContentRecordLayout } from '../../features/pdf/pdf-native-client.ts'
import type { PdfPagePoint } from './pdf-text-selection.ts'

export function pdfInlineRecords(body: PdfStructuredContent) {
  return body.kind === PdfObjectKind.PARAGRAPH ? body.blocks : body.kind === PdfObjectKind.LIST ? body.items : body.cells
}

export function changePdfInlineRecord(body: PdfStructuredContent, id: string, text: string, selection?: { start: number; end: number }): PdfStructuredContent {
  const records = pdfInlineRecords(body)
  if (!records.some(record => record.id === id)) throw new RangeError('PDF text record no longer exists.')
  if (records.find(record => record.id === id)!.text === text) return body
  // Reuse the canonical record validator without renormalizing the entire table
  // on every input. Reject byte limits and forbidden control characters atomically.
  normalizePdfStructuredContent({ kind: 'paragraph', blocks: [{ id, text }] })
  if (body.kind === PdfObjectKind.TABLE) return { ...body, cells: body.cells.map(cell => cell.id === id ? { ...cell, text } : cell) }
  const update = <T extends { id: string; text: string }>(record: T): T => {
    const insertedLength = selection && text.length - record.text.length + selection.end - selection.start
    if (selection && insertedLength !== undefined && insertedLength >= 0
      && text.slice(0, selection.start) === record.text.slice(0, selection.start)
      && text.slice(selection.start + insertedLength) === record.text.slice(selection.end)) {
      return replacePdfTextRecordRange(record, selection.start, selection.end, text.slice(selection.start, selection.start + insertedLength))
    }
    return updatePdfTextRecord(record, text)
  }
  if (body.kind === PdfObjectKind.PARAGRAPH) return { ...body, blocks: body.blocks.map(block => block.id === id ? update(block) : block) }
  return { ...body, items: body.items.map(item => item.id === id ? update(item) : item) }
}

export function pdfInlineAppearance(object: PdfContentObject, body?: PdfStructuredContent, id?: string, layout?: PdfContentRecordLayout,
  selection?: { start: number; end: number }): PdfContentObject {
  if (!body || !id) return object
  const record = pdfInlineRecords(body).find(record => record.id === id)
  if (!record) return object
  if (body.kind === PdfObjectKind.TABLE) {
    const cell = body.cells.find(cell => cell.id === id)!
    const style = layout?.cellStyle ?? mergePdfTableCellStyle(body.defaultCellStyle, cell.style ?? {}), fill = style.fill
    return { ...object, body, text: cell.text, alignment: style.horizontalAlignment ?? object.alignment,
      fontName: style.fontFamily ?? object.fontName, fontSize: style.fontSize ?? object.fontSize,
      horizontalScale: style.horizontalScale ?? object.horizontalScale, charSpacing: style.charSpacing ?? object.charSpacing,
      bold: style.bold ?? object.bold, italic: style.italic ?? object.italic,
      underline: style.underline ?? object.underline, strikeout: style.strikeout ?? object.strikeout,
      baseline: style.baseline ?? object.baseline,
      textBackgroundColor: style.textBackgroundColor === undefined ? object.textBackgroundColor
        : style.textBackgroundColor === null ? null : pdfStructuredRgb(style.textBackgroundColor),
      textColor: layout?.textColor ?? (style.fontColor ? pdfStructuredRgb(style.fontColor) : object.textColor),
      fill: style.noFill ? null : layout?.fill !== undefined ? layout.fill : fill ? pdfStructuredRgb(typeof fill === 'object' && 'color' in fill ? fill.color : fill) : object.fill }
  }
  const block = body.kind === PdfObjectKind.PARAGRAPH ? body.blocks.find(block => block.id === id)! : body.items.find(item => item.id === id)!
  const style = selection ? pdfTextRecordStyleAt(block, selection.start, selection.start === selection.end ? 'backward' : 'forward') : block.textStyle
  return { ...object, body, text: block.text, fontName: style?.fontFamily ?? object.fontName,
    fontSize: style?.fontSize ?? object.fontSize, bold: style?.bold ?? object.bold,
    italic: style?.italic ?? object.italic, underline: style?.underline ?? object.underline, strikeout: style?.strikeout ?? object.strikeout,
    baseline: style?.baseline ?? object.baseline,
    textBackgroundColor: style?.textBackgroundColor === undefined ? object.textBackgroundColor
      : style.textBackgroundColor === null ? null : pdfStructuredRgb(style.textBackgroundColor),
    alignment: block.style?.align ?? object.alignment,
    textColor: style?.fill ? pdfStructuredRgb(style.fill) : object.textColor }
}

/** The host scale already includes CSS px per PDF point and viewport zoom.
 * Multiple spacing follows the active font; legacy/exact spacing stays in pt. */
export function pdfInlineLineHeight(object: PdfContentObject, recordId: string | undefined, scale: number): number {
  const body = object.body
  const record = body?.kind === PdfObjectKind.PARAGRAPH ? body.blocks.find(block => block.id === recordId)
    : body?.kind === PdfObjectKind.LIST ? body.items.find(item => item.id === recordId) : undefined
  const style = record?.style
  const points = style?.lineHeightMode === 'multiple' ? object.fontSize * (style.lineHeight ?? 1.2)
    : style?.lineHeight ?? object.fontSize * 1.2
  return points * scale
}

/** Projects the native layout into CSS pixels, including page and object rotation. */
export function pdfInlinePlacement(object: PdfContentObject, bounds: readonly number[], width: number, height: number, rotation: number) {
  const [left, top, right, bottom] = object.bounds
  const orientation = (rotation - object.basisRotation + 360) % 360
  const displayedWidth = (right - left) * width, displayedHeight = (bottom - top) * height
  const w = orientation % 180 === 0 ? displayedWidth : displayedHeight
  const h = orientation % 180 === 0 ? displayedHeight : displayedWidth
  const angle = object.angle + orientation, radians = angle * Math.PI / 180
  const x = ((bounds[0]! + bounds[2]!) / 2 - .5) * w * (object.flipX ? -1 : 1)
  const y = ((bounds[1]! + bounds[3]!) / 2 - .5) * h * (object.flipY ? -1 : 1)
  const boxWidth = (bounds[2]! - bounds[0]!) * w, boxHeight = (bounds[3]! - bounds[1]!) * h
  return { left: (left + right) / 2 * width + x * Math.cos(radians) - y * Math.sin(radians) - boxWidth / 2,
    top: (top + bottom) / 2 * height + x * Math.sin(radians) + y * Math.cos(radians) - boxHeight / 2,
    width: boxWidth, height: boxHeight, angle }
}

export function pdfInlineRecordAtPoint(object: PdfContentObject, records: readonly PdfContentRecordLayout[], point: PdfPagePoint,
  width: number, height: number, rotation: number): string | undefined {
  let nearest: string | undefined, distance = Infinity
  for (const record of records) {
    const box = pdfInlinePlacement(object, record.bounds, width, height, rotation)
    const x = point.x * width - box.left - box.width / 2, y = point.y * height - box.top - box.height / 2
    const angle = -box.angle * Math.PI / 180
    const dx = Math.max(0, Math.abs(x * Math.cos(angle) - y * Math.sin(angle)) - box.width / 2)
    const dy = Math.max(0, Math.abs(x * Math.sin(angle) + y * Math.cos(angle)) - box.height / 2)
    if (!dx && !dy) return record.id
    const next = dx * dx + dy * dy
    if (next < distance) { distance = next; nearest = record.id }
  }
  return nearest
}
