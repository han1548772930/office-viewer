import type { SheetWatermarkRichText, SheetWatermarkTextConfig, SheetWatermarkTextParagraph, SheetWatermarkTextRun } from '../../domain/sheet-watermark.ts'
import { sheetWatermarkRichTextContent } from './sheet-watermark-rich-text-model.ts'

export function sheetWatermarkTextRun(config: SheetWatermarkTextConfig): SheetWatermarkTextRun {
  return { text: '', fontFamily: config.fontFamily ?? 'Arial', fontSize: config.fontSize, color: config.color,
    opacity: 1, bold: config.bold, italic: config.italic, underline: false, strike: false, verticalAlign: 'baseline' }
}
export function sheetWatermarkTextParagraph(run: SheetWatermarkTextRun, direction: SheetWatermarkTextConfig['direction'] = 'inherit'): SheetWatermarkTextParagraph {
  return { runs: [{ ...run }], align: 'left', direction: direction === 'inherit' ? 'auto' : direction,
    spacingRule: 'auto', lineHeight: 1.2, spaceBefore: 0, spaceAfter: 0, indentStart: 0, indentEnd: 0, indentFirstLine: 0 }
}
/** These are explicit editor defaults, not a claim to have measured a font.
 * The shared text engine measures and wraps into this editable 320px box. */
export function createSheetWatermarkRichTextDraft(config: SheetWatermarkTextConfig): SheetWatermarkRichText {
  const text = (config.content ?? '').replace(/\r\n?/gu, '\n'), run = sheetWatermarkTextRun(config)
  const paragraphs = text.split('\n').map(text => sheetWatermarkTextParagraph({ ...run, text }, config.direction))
  return { paragraphs, width: config.fitWidth ?? 320, height: config.fitHeight ?? Math.max(80, Math.min(100000, paragraphs.length * config.fontSize * 1.5)),
    marginLeft: 0, marginTop: 0, marginRight: 0, marginBottom: 0, anchor: 'top', wrap: true,
    fit: config.fitWidth !== undefined ? 'box' : 'none' }
}
export function setSheetWatermarkRichText(config: SheetWatermarkTextConfig, value: SheetWatermarkRichText): void {
  config.richText = value; config.content = sheetWatermarkRichTextContent(value)
  delete config.fitWidth; delete config.fitHeight
}
/** Explicitly selecting a uniform style keeps the visible text and uses the
 * first visible author's typeface, size, paint and alpha. Multiline content
 * is promoted back to a uniform textbox by the editor commit adapter. */
export function collapseSheetWatermarkRichText(config: SheetWatermarkTextConfig): void {
  const rich = config.richText
  if (!rich) return
  const first = rich.paragraphs.flatMap(paragraph => paragraph.runs).find(run => run.text) ?? rich.paragraphs[0]?.runs[0]
  config.content = sheetWatermarkRichTextContent(rich).replaceAll('\u2028', '\n')
  if (first) {
    config.fontFamily = first.fontFamily; config.fontSize = first.fontSize; config.color = first.color
    config.bold = first.bold; config.italic = first.italic; config.opacity *= first.opacity
  }
  delete config.richText; delete config.fitWidth; delete config.fitHeight
}
