import { PdfObjectKind } from './pdf-kinds.ts'
import { mergePdfTableCellStyle } from './pdf-table-theme.ts'
import type { PdfContentObject, PdfContentAlignment } from './pdf-content-object-model.ts'
import type { PdfBlockTextStyle, PdfListKind, PdfListPreset, PdfParagraphBlock, PdfParagraphStyle, PdfStructuredContent, PdfTextBaseline, PdfTextListStyle } from './pdf-structured-content.ts'
import { pdfTextRecordStyleAt, setPdfListItemLevel, setPdfTextRecordStyle, validatePdfTextRecordSelection } from './pdf-structured-records.ts'
import { normalizePdfTextListStyle, pdfStructuredRgb } from './pdf-structured-content.ts'

export interface PdfTextFormatting {
  readonly fontName?: string
  readonly fontSize?: number
  readonly horizontalScale?: number
  readonly charSpacing?: number
  readonly bold?: boolean
  readonly italic?: boolean
  readonly underline?: boolean
  readonly strikeout?: boolean
  readonly textColor?: string
  readonly baseline?: PdfTextBaseline
  readonly textBackgroundColor?: string | null
  readonly alignment?: PdfContentAlignment
  readonly listKind?: PdfListKind | 'none'
  readonly listPreset?: PdfListPreset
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
  const base = { fontName: object.fontName, fontSize: object.fontSize, horizontalScale: object.horizontalScale ?? 100, charSpacing: object.charSpacing ?? 0, bold: object.bold, italic: object.italic,
    underline: object.underline ?? false, strikeout: object.strikeout ?? false, textColor: hex(object.textColor), alignment: object.alignment,
    baseline: object.baseline ?? 'normal', textBackgroundColor: object.textBackgroundColor ? hex(object.textBackgroundColor) : null,
    listKind: 'none' as const, listPreset: undefined }
  if (!body) return base
  let result: PdfTextFormatting | undefined
  const add = (style: PdfBlockTextStyle | undefined, alignment: PdfContentAlignment | undefined, color = style?.fill, list: PdfTextListStyle | null = null) => {
    const next: PdfTextFormatting = { fontName: style?.fontFamily ?? base.fontName, fontSize: style?.fontSize ?? base.fontSize,
      horizontalScale: style?.horizontalScale ?? base.horizontalScale, charSpacing: style?.charSpacing ?? base.charSpacing,
      bold: style?.bold ?? base.bold, italic: style?.italic ?? base.italic,
      underline: style?.underline ?? base.underline, strikeout: style?.strikeout ?? base.strikeout,
      textColor: color === undefined ? base.textColor : hex(color), alignment: alignment ?? base.alignment,
      baseline: style?.baseline ?? base.baseline,
      textBackgroundColor: style?.textBackgroundColor === undefined ? base.textBackgroundColor : style.textBackgroundColor === null ? null : hex(style.textBackgroundColor),
      listKind: list?.kind ?? 'none', listPreset: list?.preset }
    result = result ? { fontName: result.fontName === next.fontName ? result.fontName : undefined,
      fontSize: result.fontSize === next.fontSize ? result.fontSize : undefined,
      horizontalScale: result.horizontalScale === next.horizontalScale ? result.horizontalScale : undefined,
      charSpacing: result.charSpacing === next.charSpacing ? result.charSpacing : undefined,
      bold: result.bold === next.bold ? result.bold : undefined, italic: result.italic === next.italic ? result.italic : undefined,
      underline: result.underline === next.underline ? result.underline : undefined,
      strikeout: result.strikeout === next.strikeout ? result.strikeout : undefined,
      textColor: result.textColor === next.textColor ? result.textColor : undefined,
      baseline: result.baseline === next.baseline ? result.baseline : undefined,
      textBackgroundColor: result.textBackgroundColor === next.textBackgroundColor ? result.textBackgroundColor : undefined,
      listKind: result.listKind === next.listKind ? result.listKind : undefined,
      listPreset: result.listPreset === next.listPreset ? result.listPreset : undefined,
      alignment: result.alignment === next.alignment ? result.alignment : undefined } : next
  }
  if (body.kind === PdfObjectKind.TABLE) {
    const hidden = new Set<number>()
    if (!selection.recordId) for (const merge of body.merges) {
      for (let row = merge.top; row <= merge.bottom; row++) for (let column = merge.left; column <= merge.right; column++) {
        if (row !== merge.top || column !== merge.left) hidden.add(row * body.columnCount + column)
      }
    }
    body.cells.forEach((cell, index) => {
      if (selection.recordId ? cell.id === selection.recordId : !hidden.has(index)) {
        const { fill: _background, ...style } = mergePdfTableCellStyle(body.defaultCellStyle, cell.style ?? {})
        add(style, style.horizontalAlignment, style.fontColor, cell.list ?? null)
      }
    })
  } else {
    for (const record of body.kind === PdfObjectKind.PARAGRAPH ? body.blocks : body.items) {
      if (selection.recordId && record.id !== selection.recordId) continue
      const selected = selection.recordId !== undefined && selection.start !== undefined
      const start = selected ? selection.start! : 0, end = selected ? selection.end ?? start : record.text.length
      validatePdfTextRecordSelection(record.text, start, end)
      const list = pdfTextRecordListStyle(body, record.id)
      if (start === end) add(pdfTextRecordStyleAt(record, start, 'backward'), record.style?.align, undefined, list)
      else if (record.textRuns) {
        // Runs inherit the object independently of the record's empty-text default.
        for (const run of record.textRuns) if (run.start < end && run.end > start) add(run.textStyle, record.style?.align, undefined, list)
      } else add(record.textStyle, record.style?.align, undefined, list)
    }
  }
  if (!result && selection.recordId !== undefined) throw new RangeError('PDF text formatting record no longer exists.')
  return result ?? base
}

/** Per-record membership takes precedence over the legacy list object's default. */
export function pdfTextRecordListStyle(body: PdfStructuredContent, recordId: string): PdfTextListStyle | null {
  const record = (body.kind === PdfObjectKind.PARAGRAPH ? body.blocks : body.kind === PdfObjectKind.LIST ? body.items : body.cells).find(record => record.id === recordId)
  if (!record) throw new RangeError('PDF list formatting record no longer exists.')
  if (record.list !== undefined) return record.list
  if (body.kind !== PdfObjectKind.LIST) return null
  const item = body.items.find(item => item.id === recordId)!
  return item.paragraph ? null : { kind: body.listKind, preset: body.preset, level: item.level, startNumber: body.startNumber }
}

/** Keeps the original element and record IDs while changing paragraph list semantics. */
export function formatPdfTextList(body: PdfStructuredContent, style: PdfTextListStyle | null, recordId?: string): PdfStructuredContent {
  const list = normalizePdfTextListStyle(style)
  let found = false
  const update = <T extends { readonly id: string; readonly list?: PdfTextListStyle | null }>(record: T): T => {
    if (recordId !== undefined && record.id !== recordId) return record
    found = true
    return { ...record, list }
  }
  const next = body.kind === PdfObjectKind.PARAGRAPH ? { ...body, blocks: body.blocks.map(update) }
    : body.kind === PdfObjectKind.LIST ? { ...body, items: (list?.level !== undefined && recordId !== undefined
      ? setPdfListItemLevel(body.items, recordId, list.level) : body.items).map(record => {
      const next = update(record)
      return next !== record && list ? { ...next, paragraph: undefined, list: { ...list, level: record.level } } : next
    }) } : { ...body, cells: body.cells.map(update) }
  if (!found && recordId !== undefined) throw new RangeError('PDF list formatting record no longer exists.')
  return next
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
  if (body.kind === PdfObjectKind.PARAGRAPH) next = { ...body, blocks: body.blocks.map(format) }
  else if (body.kind === PdfObjectKind.LIST) next = { ...body, items: body.items.map(format) }
  else {
    const { fill, ...typography } = style
    next = { ...body, cells: body.cells.map(cell => matches(cell.id) ? { ...cell, style: { ...cell.style, ...typography,
      ...(Object.hasOwn(style, 'fill') ? { fontColor: fill } : {}),
      ...(paragraph && Object.hasOwn(paragraph, 'align') ? { horizontalAlignment: paragraph.align } : {}) } } : cell) }
  }
  if (!found && recordId !== undefined) throw new RangeError('PDF text formatting record no longer exists.')
  return next
}
