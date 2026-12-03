import type { SheetWatermarkRichText, SheetWatermarkTextParagraph, SheetWatermarkTextRun, SheetWatermarkTextTabStop } from '../../domain/sheet-watermark.ts'
import { normalizeSheetWatermarkTextPaint } from './sheet-watermark-paint-model.ts'
import { normalizeSheetShapeTextWarp } from '../sheet-shapes/sheet-shape-text-warp-model.ts'

function invalid(message = '水印分段文字配置无效。'): never { throw new TypeError(`SHEET_WATERMARK_INVALID: ${message}`) }
function object(raw: unknown, allowed: readonly string[]): Record<string, unknown> {
  if (!raw || typeof raw !== 'object' || Array.isArray(raw) || Object.keys(raw).some(key => !allowed.includes(key))) invalid()
  return raw as Record<string, unknown>
}
function numeric(raw: unknown, min: number, max: number): number {
  if (typeof raw !== 'number' || !Number.isFinite(raw) || raw < min || raw > max) invalid()
  return raw
}
function flag(raw: unknown): boolean { if (typeof raw !== 'boolean') invalid(); return raw }
function string(raw: unknown, maximum: number): string { if (typeof raw !== 'string' || raw.length > maximum) invalid(); return raw }
function choice<const T extends string>(raw: unknown, values: readonly T[]): T {
  const value = values.find(value => value === raw)
  if (value === undefined) invalid()
  return value
}
export function sheetWatermarkRichTextContent(value: SheetWatermarkRichText): string {
  return value.paragraphs.map(paragraph => paragraph.runs.map(run => run.text).join('')).join('\n')
}
/** The outer model checks JSON/accessors/UTF-16 and byte budgets before this
 * validator reads any nested fields. The returned author is fully detached. */
export function normalizeSheetWatermarkRichText(raw: unknown): SheetWatermarkRichText {
  const value = object(raw, ['paragraphs', 'width', 'height', 'marginLeft', 'marginTop', 'marginRight', 'marginBottom', 'anchor', 'wrap', 'fit', 'fontScale', 'lineSpacingReduction', 'overflowX', 'overflowY',
    'direction', 'rotation', 'upright', 'columnCount', 'columnSpacing', 'rightToLeftColumns', 'firstLastParagraphSpacing', 'anchorCenter', 'warp'])
  if (!Array.isArray(value.paragraphs) || value.paragraphs.length < 1 || value.paragraphs.length > 256) invalid('水印段落数量须为1至256。')
  let runCount = 0, tabCount = 0
  const paintGroups = new Map<string, string>()
  const paragraphs: SheetWatermarkTextParagraph[] = value.paragraphs.map(raw => {
    const paragraph = object(raw, ['runs', 'align', 'direction', 'lineHeight', 'spacingRule', 'spaceBefore', 'spaceAfter', 'indentStart', 'indentEnd', 'indentFirstLine', 'tabStops', 'defaultTabSize'])
    if (!Array.isArray(paragraph.runs) || paragraph.runs.length < 1 || (runCount += paragraph.runs.length) > 4096) invalid('水印文字片段超过4096项。')
    const runs: SheetWatermarkTextRun[] = paragraph.runs.map(raw => {
      const run = object(raw, ['text', 'fontFamily', 'fontSize', 'color', 'opacity', 'bold', 'italic', 'underline', 'strike', 'verticalAlign', 'rightToLeft', 'paint', 'paintGroup'])
      const fontFamily = string(run.fontFamily, 256), color = string(run.color, 128), text = string(run.text, 32_768)
      if (!fontFamily.trim() || /[\u0000-\u001f\u007f]/u.test(fontFamily) || !color.trim() || /[\u0000-\u001f]/u.test(color)
        || /[\r\n]/u.test(text)) invalid('片段文字须使用段落或行分隔，字体和颜色须有效。')
      const result: SheetWatermarkTextRun = { text, fontFamily, color, fontSize: numeric(run.fontSize, 1, 512), opacity: numeric(run.opacity, 0, 1),
        bold: flag(run.bold), italic: flag(run.italic), underline: flag(run.underline), strike: flag(run.strike),
        verticalAlign: choice(run.verticalAlign, ['baseline', 'subscript', 'superscript']),
        ...(run.rightToLeft === undefined ? {} : { rightToLeft: flag(run.rightToLeft) }),
        ...(run.paint === undefined ? {} : { paint: normalizeSheetWatermarkTextPaint(run.paint) }) }
      if (run.paintGroup !== undefined) {
        const id = string(run.paintGroup, 1024), signature = JSON.stringify([result.paint, result.opacity])
        if (!id.trim() || !result.paint || paintGroups.has(id) && paintGroups.get(id) !== signature) invalid('同一文字绘图组必须共用填充、描边、效果和透明度。')
        paintGroups.set(id, signature); result.paintGroup = id
      }
      return result
    })
    const spacingRule = choice(paragraph.spacingRule, ['auto', 'exact', 'atLeast'])
    const result: SheetWatermarkTextParagraph = { runs, align: choice(paragraph.align, ['left', 'center', 'right', 'justify']), direction: choice(paragraph.direction, ['ltr', 'rtl', 'auto']),
      spacingRule, lineHeight: numeric(paragraph.lineHeight, .01, spacingRule === 'auto' ? 100 : 100_000),
      spaceBefore: numeric(paragraph.spaceBefore, 0, 100_000), spaceAfter: numeric(paragraph.spaceAfter, 0, 100_000),
      indentStart: numeric(paragraph.indentStart, -100_000, 100_000), indentEnd: numeric(paragraph.indentEnd, -100_000, 100_000),
      indentFirstLine: numeric(paragraph.indentFirstLine, -100_000, 100_000) }
    if (paragraph.defaultTabSize !== undefined) result.defaultTabSize = numeric(paragraph.defaultTabSize, .01, 100_000)
    if (paragraph.tabStops !== undefined) {
      if (!Array.isArray(paragraph.tabStops) || (tabCount += paragraph.tabStops.length) > 4096) invalid('水印制表位超过4096项。')
      const positions = new Set<number>()
      result.tabStops = paragraph.tabStops.map(raw => {
        const stop = object(raw, ['position', 'align', 'leader']), position = numeric(stop.position, 0, 100_000)
        if (positions.has(position)) invalid('同一段落的制表位位置不能重复。')
        positions.add(position)
        return { position, align: choice(stop.align, ['left', 'center', 'right', 'decimal', 'bar']),
          leader: choice(stop.leader, ['none', 'dots', 'dashes', 'underline', 'middleDots']) } satisfies SheetWatermarkTextTabStop
      }).sort((a, b) => a.position - b.position)
    }
    return result
  })
  const result: SheetWatermarkRichText = { paragraphs, width: numeric(value.width, 1, 100_000), height: numeric(value.height, 1, 100_000),
    marginLeft: numeric(value.marginLeft, 0, 100_000), marginRight: numeric(value.marginRight, 0, 100_000),
    marginTop: numeric(value.marginTop, 0, 100_000), marginBottom: numeric(value.marginBottom, 0, 100_000),
    anchor: choice(value.anchor, ['top', 'center', 'bottom', 'justify', 'distributed']), wrap: flag(value.wrap), fit: choice(value.fit, ['box', 'shrink', 'none', 'resize']) }
  if (value.overflowX !== undefined) result.overflowX = choice(value.overflowX, ['clip', 'overflow'])
  if (value.overflowY !== undefined) result.overflowY = choice(value.overflowY, ['clip', 'overflow'])
  if (value.fontScale !== undefined) result.fontScale = numeric(value.fontScale, .00001, 1)
  if (value.lineSpacingReduction !== undefined) result.lineSpacingReduction = numeric(value.lineSpacingReduction, 0, .99999)
  if (value.direction !== undefined) result.direction = choice(value.direction, ['horizontal', 'vertical', 'vertical270', 'stacked', 'eastAsianVertical', 'mongolianVertical', 'wordArtVerticalRtl'])
  if (value.rotation !== undefined) result.rotation = numeric(value.rotation, -360000, 360000)
  for (const key of ['upright', 'rightToLeftColumns', 'firstLastParagraphSpacing', 'anchorCenter'] as const) if (value[key] !== undefined) result[key] = flag(value[key])
  if (value.columnCount !== undefined) { const count = numeric(value.columnCount, 1, 16); if (!Number.isInteger(count)) invalid('文本框栏数须为1至16的整数。'); result.columnCount = count }
  if (value.columnSpacing !== undefined) result.columnSpacing = numeric(value.columnSpacing, 0, 100_000)
  if (value.warp !== undefined) result.warp = normalizeSheetShapeTextWarp(value.warp)
  if (result.width <= result.marginLeft + result.marginRight || result.height <= result.marginTop + result.marginBottom) invalid('水印文本框内边距须留出正向宽高。')
  const columnsWidth = result.direction && result.direction !== 'horizontal' ? result.height - result.marginTop - result.marginBottom : result.width - result.marginLeft - result.marginRight
  if (columnsWidth <= ((result.columnCount ?? 1) - 1) * (result.columnSpacing ?? 0)) invalid('文本框栏间距须留出正向栏宽。')
  if (sheetWatermarkRichTextContent(result).length > 32_768) invalid('分段水印文字超过32768字符。')
  return result
}
