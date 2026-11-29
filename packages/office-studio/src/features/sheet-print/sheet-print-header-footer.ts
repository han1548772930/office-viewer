import type { SheetPrintHeaderFooter } from '../../domain/sheet-print.ts'
import type { DrawCommand } from '../../rendering/contracts.ts'
import type { SheetPrintPage } from './sheet-print-layout.ts'

export interface SheetPrintFieldContext { workbookName: string; page: SheetPrintPage; now: Date; locale?: string }
/** Replacements share one captured timestamp for the complete print job. */
export function sheetPrintFieldText(source: string, context: SheetPrintFieldContext): string {
  const { page, now, workbookName } = context, locale = context.locale ?? 'zh-CN'
  const date = (options: Intl.DateTimeFormatOptions) => new Intl.DateTimeFormat(locale, options).format(now)
  const two = (value: number) => String(value).padStart(2, '0'), iso = `${now.getFullYear()}-${two(now.getMonth() + 1)}-${two(now.getDate())}`,
    clock = `${two(now.getHours())}:${two(now.getMinutes())}`, chinese = /^zh(?:-|$)/i.test(locale)
  const fields: Record<string, () => string> = {
    WorkbookTitle: () => workbookName, WorksheetTitle: () => page.sheetName, Page: () => String(page.number), SheetPage: () => String(page.sheetNumber),
    TotalPage: () => String(page.total), TotalSheetPage: () => String(page.sheetTotal),
    DateA: () => iso, DateB: () => `${two(now.getMonth() + 1)}-${two(now.getDate())}`, DateC: () => chinese ? iso.replaceAll('-', '/') : date({ year: 'numeric', month: '2-digit', day: '2-digit' }),
    DateD: () => chinese ? `${two(now.getMonth() + 1)}月${two(now.getDate())}日` : date({ month: 'long', day: 'numeric' }), DateE: () => iso.replaceAll('-', '/'),
    TimeA: () => `${clock}:${two(now.getSeconds())}`, TimeB: () => clock,
    TimeC: () => chinese ? `${clock}:${two(now.getSeconds())}` : date({ hour: 'numeric', minute: '2-digit', second: '2-digit' }), TimeD: () => chinese ? clock : date({ hour: 'numeric', minute: '2-digit' }),
  }
  return source.replace(/@(WorkbookTitle|WorksheetTitle|TotalSheetPage|TotalPage|SheetPage|Page|Date[A-E]|Time[A-D])/g, (match, name: string) => fields[name]?.() ?? match)
}
export function sheetPrintHeaderFooter(page: SheetPrintPage): SheetPrintHeaderFooter {
  if (page.render.isCustomHeaderFooter) return { ...page.render.headerFooterSetting }
  const values: SheetPrintHeaderFooter = { topLeft: '', topCenter: '', topRight: '', bottomLeft: '', bottomCenter: '', bottomRight: '' }
  const presets = page.render.headerFooter
  if (presets.includes('WorkbookTitle')) values.topLeft = '@WorkbookTitle'
  if (presets.includes('WorksheetTitle')) values.topRight = '@WorksheetTitle'
  if (presets.includes('Date')) values.bottomLeft = '@DateC'
  if (presets.includes('Time')) values.bottomLeft += `${values.bottomLeft ? ' ' : ''}@TimeA`
  if (presets.includes('PageSize')) values.bottomRight = '@Page'
  return values
}
export function sheetPrintHeaderFooterCommands(context: SheetPrintFieldContext): DrawCommand[] {
  const { page } = context, values = sheetPrintHeaderFooter(page), left = Math.max(8, page.margin.left), right = page.size.w - Math.max(8, page.margin.right),
    width = Math.max(1, (right - left) / 3), result: DrawCommand[] = []
  if (!page.render.isCustomHeaderFooter) {
    const date = page.render.headerFooter.includes('Date'), time = page.render.headerFooter.includes('Time')
    if (date || time) values.bottomLeft = date && time ? context.now.toLocaleString(context.locale) : date ? context.now.toLocaleDateString(context.locale) : context.now.toLocaleTimeString(context.locale)
  }
  for (const side of ['top', 'bottom'] as const) for (const [index, align] of (['Left', 'Center', 'Right'] as const).entries()) {
    const value = sheetPrintFieldText(values[`${side}${align}`], context), lines = value.split(/\r?\n/)
    const band = side === 'top' ? Math.max(24, page.margin.top) : Math.max(24, page.margin.bottom)
    const x = left + width * index, y = side === 'top' ? 0 : page.size.h - band
    for (const [line, text] of lines.entries()) if (text) result.push({ kind: 'text', text, x: x + (align === 'Left' ? 0 : align === 'Center' ? width / 2 : width),
      y: y + band / 2 + (line - (lines.length - 1) / 2) * 14, font: '13px Arial', color: '#1f2937', baseline: 'middle',
      align: align.toLowerCase() as 'left' | 'center' | 'right', clip: { x, y, width, height: band }, maxWidth: width })
  }
  return result
}
