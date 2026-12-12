import { SHEET_PRINT_HEADER_FOOTER_SYMBOLS as symbols, type SheetPrintHeaderFooter } from '../../domain/sheet-print.ts'

export const printHeaderPositions = [
  { value: 'topLeft', label: '页眉左侧' }, { value: 'topCenter', label: '页眉中间' }, { value: 'topRight', label: '页眉右侧' },
  { value: 'bottomLeft', label: '页脚左侧' }, { value: 'bottomCenter', label: '页脚中间' }, { value: 'bottomRight', label: '页脚右侧' },
] satisfies { value: keyof SheetPrintHeaderFooter; label: string }[]

const fieldLabels = {
  Page: '页码', SheetPage: '子表页码', PageTotal: '总页数', SheetPageTotal: '子表总页数',
  WorkbookTitle: '工作簿标题', WorksheetTitle: '工作表名称',
  DateA: '日期1', DateB: '日期2', DateC: '日期3', DateD: '日期4', DateE: '日期5',
  TimeA: '时间1', TimeB: '时间2', TimeC: '时间3', TimeD: '时间4',
} satisfies Record<keyof typeof symbols, string>
export const printHeaderSymbols = (Object.keys(fieldLabels) as (keyof typeof symbols)[]).map(key => ({
  value: symbols[key], label: `${fieldLabels[key]} (${symbols[key]})`,
}))

/** Ant textarea offsets are UTF-16. Existing field identifiers are indivisible insertion targets. */
export function insertPrintHeaderSymbol(text: string, offset: number, value: unknown): { text: string; caret: number } | undefined {
  if (!Number.isInteger(offset) || offset < 0 || offset > text.length || typeof value !== 'string'
    || !printHeaderSymbols.some(option => option.value === value)) return
  if (offset > 0 && offset < text.length && text.codePointAt(offset - 1)! > 0xffff) offset++
  const start = text.lastIndexOf('@', offset - 1)
  if (start >= 0 && start < offset) {
    const field = printHeaderSymbols.find(option => text.startsWith(option.value, start))
    if (field) offset = Math.max(offset, start + field.value.length)
  }
  return { text: text.slice(0, offset) + value + text.slice(offset), caret: offset + value.length }
}
