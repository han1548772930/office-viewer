import { PdfObjectKind } from './pdf-kinds.ts'
import { normalizePdfStructuredContent, normalizePdfTextRuns, type PdfBlockTextStyle, type PdfParagraphBlock,
  type PdfParagraphContent, type PdfStructuredContent, type PdfTextRun } from './pdf-structured-content.ts'
import { pdfTextRecordRuns, pdfTextRecordStyleAt, setPdfTextRecordRangeStyle, setPdfTextRecordStyle,
  updatePdfTextRecord, validatePdfTextRecordSelection } from './pdf-structured-records.ts'

/** Text-box stories share the existing paragraph/run kernel. The legacy text
 * field remains a derived compatibility value when a durable body is present.
 * Reference: pdfs 1.6.3 FPdfTextBox.setText/setTextStyle and its UTF-16 range. */
export function pdfTextBoxContent(text: string, body?: PdfStructuredContent): PdfParagraphContent {
  if (body && body.kind !== PdfObjectKind.PARAGRAPH) throw new TypeError('PDF text boxes require a paragraph story.')
  return normalizePdfStructuredContent(body ?? { kind: 'paragraph', blocks: [{ id: 'text', text }] }) as PdfParagraphContent
}

export function pdfTextBoxText(body: PdfParagraphContent): string { return body.blocks.map(block => block.text).join('\n') }

/** Flatten only for whole-story APIs, preserving existing text and compatible
 * run styling across paragraph separators before a replacement is prepared. */
export function pdfTextBoxRecord(body: PdfParagraphContent): PdfParagraphBlock {
  const text = pdfTextBoxText(body), runs: PdfTextRun[] = []
  let offset = 0
  for (const [index, block] of body.blocks.entries()) {
    if (index) {
      const previous = body.blocks[index - 1]!
      runs.push({ start: offset, end: offset + 1, textStyle: pdfTextRecordStyleAt(previous, previous.text.length, 'backward') })
      offset++
    }
    for (const run of pdfTextRecordRuns(block)) runs.push({ ...run, start: run.start + offset, end: run.end + offset })
    offset += block.text.length
  }
  return { id: body.blocks[0]?.id ?? 'text', text, style: body.blocks[0]?.style,
    ...(body.blocks[0]?.list === undefined ? {} : { list: body.blocks[0].list }),
    textStyle: body.blocks[0]?.textStyle, textRuns: normalizePdfTextRuns(text, runs) }
}

export function replacePdfTextBoxText(body: PdfParagraphContent, text: string): PdfParagraphContent {
  if (text === pdfTextBoxText(body)) return body
  const record = updatePdfTextRecord(pdfTextBoxRecord(body), text)
  return pdfTextBoxContent(text, { ...body, blocks: [record] })
}

export function formatPdfTextBoxContent(body: PdfParagraphContent, style: PdfBlockTextStyle,
  range?: { readonly start: number; readonly end: number }): PdfParagraphContent {
  const text = pdfTextBoxText(body)
  if (range) validatePdfTextRecordSelection(text, range.start, range.end)
  if (range && range.start === range.end && text) return body
  let offset = 0
  const blocks = (body.blocks.length ? body.blocks : [{ id: 'text', text: '' }]).map(block => {
    const start = offset
    offset += block.text.length + 1
    if (!range || !text) return setPdfTextRecordStyle(block, style)
    const from = Math.max(0, range.start - start), to = Math.min(block.text.length, range.end - start)
    return from < to ? setPdfTextRecordRangeStyle(block, from, to, style) : block
  })
  return pdfTextBoxContent(text, { ...body, blocks })
}

/** A plain typing draft can retain the old compact representation. */
export function isPlainPdfTextBoxContent(body: PdfParagraphContent): boolean {
  const block = body.blocks[0]
  return body.blocks.length === 1 && !!block && !block.style && !block.textStyle && !block.textRuns && block.list === undefined
}
