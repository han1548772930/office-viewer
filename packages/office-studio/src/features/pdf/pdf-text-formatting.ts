import type { PdfContentObject, PdfContentAlignment } from './pdf-content-object-model.ts'
import type { PdfBlockTextStyle, PdfParagraphBlock, PdfParagraphStyle, PdfStructuredContent } from './pdf-structured-content.ts'
import { pdfTextRecordStyleAt, setPdfTextRecordStyle, validatePdfTextRecordSelection } from './pdf-structured-records.ts'
import { pdfStructuredRgb } from './pdf-structured-content.ts'

export interface PdfTextFormatting {
  readonly fontName?: string
  readonly fontSize?: number
  readonly bold?: boolean
  readonly italic?: boolean
  readonly underline?: boolean
  readonly strikeout?: boolean
  readonly textColor?: string
  readonly alignment?: PdfContentAlignment
}

export interface PdfTextFormattingSelection {
  readonly body?: PdfStructuredContent
  readonly recordId?: string
  readonly start?: number
  readonly end?: number
}

/** Mixed properties stay unset; an explicit false overrides inherited bold/italic. */
export function readPdfTextFormatting(object: PdfContentObject, selection: PdfTextFormattingSelection = {}): PdfTextFormatting {
  const body = selection.body ?? object.body
  const hex = (value: Parameters<typeof pdfStructuredRgb>[0]) => '#' + pdfStructuredRgb(value).map(channel => Math.round(channel * 255).toString(16).padStart(2, '0')).join('')
  const base = { fontName: object.fontName, fontSize: object.fontSize, bold: object.bold, italic: object.italic,
    underline: object.underline ?? false, strikeout: object.strikeout ?? false, textColor: hex(object.textColor), alignment: object.alignment }
  if (!body) return base
  let result: PdfTextFormatting | undefined
  const add = (style: PdfBlockTextStyle | undefined, alignment: PdfContentAlignment | undefined, color = style?.fill) => {
    const next = { fontName: style?.fontFamily ?? base.fontName, fontSize: style?.fontSize ?? base.fontSize,
      bold: style?.bold ?? base.bold, italic: style?.italic ?? base.italic,
      underline: style?.underline ?? base.underline, strikeout: style?.strikeout ?? base.strikeout,
      textColor: color === undefined ? base.textColor : hex(color), alignment: alignment ?? base.alignment }
    result = result ? { fontName: result.fontName === next.fontName ? result.fontName : undefined,
      fontSize: result.fontSize === next.fontSize ? result.fontSize : undefined,
      bold: result.bold === next.bold ? result.bold : undefined, italic: result.italic === next.italic ? result.italic : undefined,
      underline: result.underline === next.underline ? result.underline : undefined,
      strikeout: result.strikeout === next.strikeout ? result.strikeout : undefined,
      textColor: result.textColor === next.textColor ? result.textColor : undefined,
      alignment: result.alignment === next.alignment ? result.alignment : undefined } : next
  }
  if (body.kind === 'table') {
    const hidden = new Set<number>()
    if (!selection.recordId) for (const merge of body.merges) {
      for (let row = merge.top; row <= merge.bottom; row++) for (let column = merge.left; column <= merge.right; column++) {
        if (row !== merge.top || column !== merge.left) hidden.add(row * body.columnCount + column)
      }
    }
    body.cells.forEach((cell, index) => {
      if (selection.recordId ? cell.id === selection.recordId : !hidden.has(index)) {
        const { fill: _background, ...style } = cell.style ?? {}
        add(style, style.horizontalAlignment, style.fontColor)
      }
    })
  } else {
    for (const record of body.kind === 'paragraph' ? body.blocks : body.items) {
      if (selection.recordId && record.id !== selection.recordId) continue
      const selected = selection.recordId !== undefined && selection.start !== undefined
      const start = selected ? selection.start! : 0, end = selected ? selection.end ?? start : record.text.length
      validatePdfTextRecordSelection(record.text, start, end)
      if (start === end) add(pdfTextRecordStyleAt(record, start, 'backward'), record.style?.align)
      else if (record.textRuns) {
        // Runs inherit the object independently of the record's empty-text default.
        for (const run of record.textRuns) if (run.start < end && run.end > start) add(run.textStyle, record.style?.align)
      } else add(record.textStyle, record.style?.align)
    }
  }
  if (!result && selection.recordId !== undefined) throw new RangeError('PDF text formatting record no longer exists.')
  return result ?? base
}

/** Changes only requested properties, preserving unrelated runs, cell appearance and durable IDs. */
export function formatPdfStructuredText(body: PdfStructuredContent, style: PdfBlockTextStyle,
  paragraph?: PdfParagraphStyle, recordId?: string): PdfStructuredContent {
  let found = false
  const matches = (id: string) => {
    const match = recordId === undefined || id === recordId
    if (match) found = true
    return match
  }
  const format = <T extends PdfParagraphBlock>(record: T): T => {
    if (!matches(record.id)) return record
    const next = Object.keys(style).length ? setPdfTextRecordStyle(record, style) : record
    return paragraph ? { ...next, style: { ...next.style, ...paragraph } } : next
  }
  let next: PdfStructuredContent
  if (body.kind === 'paragraph') next = { ...body, blocks: body.blocks.map(format) }
  else if (body.kind === 'list') next = { ...body, items: body.items.map(format) }
  else {
    const { fill, ...typography } = style
    next = { ...body, cells: body.cells.map(cell => matches(cell.id) ? { ...cell, style: { ...cell.style, ...typography,
      ...(Object.hasOwn(style, 'fill') ? { fontColor: fill } : {}),
      ...(paragraph && Object.hasOwn(paragraph, 'align') ? { horizontalAlignment: paragraph.align } : {}) } } : cell) }
  }
  if (!found && recordId !== undefined) throw new RangeError('PDF text formatting record no longer exists.')
  return next
}
