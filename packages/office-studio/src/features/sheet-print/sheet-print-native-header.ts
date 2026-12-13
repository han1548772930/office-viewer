import type { SheetPrintHeaderFooter } from '../../domain/sheet-print.ts'
import type { SheetImageResource } from '../../domain/sheet-images.ts'
import type { DrawCommand } from '../../rendering/contracts.ts'
import { sheetTextGraphemes } from '../sheet-workbench/sheet-cell-text-layout.ts'
import { measureSpreadsheetText } from '../../rendering/spreadsheet/text-metrics.ts'
import type { NativePrintHeader, NativePrintHeaderRun } from '../../parser/workbookPrintHeader.ts'
import type { WorkbookNativePrintSource } from '../../parser/workbookPrintSettings.ts'
import { sheetPrintFieldText, type SheetPrintFieldContext } from './sheet-print-header-footer.ts'
import { SheetPrintError } from './sheet-print-model.ts'
import { sheetImageResourceFromDataUrl } from '../sheet-images/sheet-image-source.ts'

export interface PreparedNativePrintHeader { header: NativePrintHeader; edited?: Partial<SheetPrintHeaderFooter>; images: ReadonlyMap<string, SheetImageResource>; omitPictures?: boolean }
export function nativePrintHeaderFont(run: NativePrintHeaderRun, scale = 1): string {
  return `${run.italic ? 'italic ' : ''}${run.bold ? 'bold ' : ''}${run.fontSize * scale}px ${JSON.stringify(run.fontFamily)}`
}
export function nativePrintHeaderResources(header: NativePrintHeader, native: WorkbookNativePrintSource, edited?: Partial<SheetPrintHeaderFooter>, omitPictures = false): PreparedNativePrintHeader {
  const images = new Map<string, SheetImageResource>(), owned = new Map<string, SheetImageResource>()
  if (omitPictures) return { header, images, edited, omitPictures }
  const ordinarySlots: Record<string, keyof SheetPrintHeaderFooter> = {
    LH: 'topLeft', CH: 'topCenter', RH: 'topRight', LF: 'bottomLeft', CF: 'bottomCenter', RF: 'bottomRight',
  }
  for (const [slot, picture] of Object.entries(header.pictures)) {
    const key = ordinarySlots[slot]
    if (key && edited?.[key] !== undefined) continue
    const source = native.headerFooterDrawing!.images.find(image => image.relationshipId === picture.relationshipId)!
    let resource = owned.get(source.relationshipId)
    if (!resource) {
      resource = sheetImageResourceFromDataUrl(`data:${source.contentType};base64,${source.dataBase64}`, `header.${source.extension}`, `print-header:${source.fingerprint}`)
      owned.set(source.relationshipId, resource)
    }
    images.set(slot, resource)
  }
  return { header, images, edited }
}
/** ONLYOFFICE places all three portions across the full margin width and uses
 * the native image extent inline; a logo is never squeezed into a third-page box. */
export function nativePrintHeaderCommands(context: SheetPrintFieldContext, prepared: PreparedNativePrintHeader, pageIndex: number,
  imageSource: (resource: SheetImageResource) => CanvasImageSource | undefined): DrawCommand[] {
  const { page } = context, { header } = prepared, scale = header.scaleWithDoc ? page.scale : 1
  const variant = header.differentFirst && pageIndex === 0 ? 'first' : header.differentOddEven && pageIndex % 2 === 1 ? 'even' : 'odd'
  const left = header.alignWithMargins ? page.margin.left : 17.8 * 96 / 25.4, right = page.size.w - (header.alignWithMargins ? page.margin.right : 17.8 * 96 / 25.4)
  const clip = { x: left, y: header.headerMargin, width: Math.max(0, right - left), height: Math.max(0, page.size.h - header.headerMargin - header.footerMargin) }
  const result: DrawCommand[] = [], fields: Record<string, string> = { P: '@SheetPage', N: '@TotalPage', F: '@WorkbookTitle', A: '@WorksheetTitle', D: '@DateA', T: '@TimeA' }
  type Fragment = { run: NativePrintHeaderRun; text?: string; image?: SheetImageResource; width: number; height: number }
  for (const side of ['Header', 'Footer'] as const) for (const [section, runs] of header.sections[`${variant}${side}`].entries()) {
    const slot = `${['L', 'C', 'R'][section]}${side === 'Header' ? 'H' : 'F'}${variant === 'odd' ? '' : variant.toUpperCase()}`
    const lines: Fragment[][] = [[]]
    let used = 0
    const nextLine = () => { lines.push([]); used = 0 }
    const append = (part: Fragment) => {
      if (used > 0 && used + part.width > clip.width) nextLine()
      lines.at(-1)!.push(part); used += part.width
    }
    const position = (['Left', 'Center', 'Right'] as const)[section]!
    const override = variant === 'odd' ? prepared.edited?.[`${side === 'Header' ? 'top' : 'bottom'}${position}`] : undefined
    // Edited portions use the same defaults as sheet_print_header.rs. Keep unrelated native runs intact.
    const content: NativePrintHeaderRun[] = override === undefined ? runs : override === '' ? [] : [{
      kind: 'text', text: sheetPrintFieldText(override, context), fontFamily: 'Arial', fontSize: 11 * 4 / 3,
      bold: false, italic: false, underline: 0, strike: false, color: '#000000',
    }]
    for (const run of content) {
      if (run.kind === 'picture') {
        if (prepared.omitPictures) continue
        const picture = header.pictures[slot]!, resource = prepared.images.get(slot)!
        append({ run, image: resource, width: picture.width * scale, height: picture.height * scale }); continue
      }
      const value = run.kind === 'field' ? sheetPrintFieldText(fields[run.text]!, context) : run.text
      for (const [index, text] of value.replace(/\r\n?/g, '\n').split('\n').entries()) {
        if (index) nextLine()
        const font = nativePrintHeaderFont(run, scale), height = run.fontSize * scale * 1.2
        // Keep ordinary runs whole (and native fields literal). Only overflow
        // enters word/grapheme wrapping across the full available margin width.
        const width = measureSpreadsheetText(text, font)
        if (used + width <= clip.width) append({ run, text, width, height })
        else for (const token of text.match(/\s+|\S+/gu) ?? ['']) {
          const tokenWidth = measureSpreadsheetText(token, font)
          if (tokenWidth <= clip.width) append({ run, text: token, width: tokenWidth, height })
          else for (const { text: glyph } of sheetTextGraphemes(token)) append({ run, text: glyph, width: measureSpreadsheetText(glyph, font), height })
        }
      }
    }
    const heights = lines.map(line => Math.max(11 * 4 / 3 * scale * 1.2, ...line.map(part => part.height)))
    let y = side === 'Header' ? header.headerMargin : page.size.h - header.footerMargin - heights.reduce((sum, height) => sum + height, 0)
    for (const [index, line] of lines.entries()) {
      const width = line.reduce((sum, part) => sum + part.width, 0), height = heights[index]!
      let x = section === 0 ? left : section === 1 ? (left + right - width) / 2 : right - width
      for (const part of line) {
        if (part.image) {
          const source = imageSource(part.image)
          if (!source) throw new SheetPrintError('SHEET_PRINT_MEDIA', '页眉页脚图片尚未准备完成。')
          const [l, t, r, b] = header.pictures[slot]!.crop
          result.push({ kind: 'image', source, x, y: y + height - part.height, width: part.width, height: part.height, clip,
            sourceRect: { x: l, y: t, width: 1 - l - r, height: 1 - t - b } })
        } else if (part.text) {
          const fontSize = part.run.fontSize * scale, baseline = y + height - fontSize * 0.2
          result.push({ kind: 'text', text: part.text, font: nativePrintHeaderFont(part.run, scale), color: part.run.color,
            x, y: baseline, baseline: 'alphabetic', align: 'left', clip })
          const stroke = Math.max(0.5, fontSize / 16)
          if (part.run.strike) result.push({ kind: 'line', x1: x, x2: x + part.width, y1: baseline - fontSize * 0.3, y2: baseline - fontSize * 0.3, width: stroke, color: part.run.color, clip })
          for (let n = 0; n < part.run.underline; n++) result.push({ kind: 'line', x1: x, x2: x + part.width, y1: baseline + stroke * (2 + 2 * n), y2: baseline + stroke * (2 + 2 * n), width: stroke, color: part.run.color, clip })
        }
        x += part.width
      }
      y += height
    }
  }
  return result
}
