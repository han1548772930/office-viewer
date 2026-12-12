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

type Edit = { text: string; caret: number }
function validSelection(text: string, start: number, end: number) {
  return Number.isInteger(start) && Number.isInteger(end) && start >= 0 && start <= end && end <= text.length
}
function fieldAt(text: string, index: number) {
  const start = text.lastIndexOf('@', index)
  if (start < 0 || index < start) return
  const field = printHeaderSymbols.find(option => text.startsWith(option.value, start))
  if (field && index < start + field.value.length) return { start, end: start + field.value.length }
}
/** TextArea uses UTF-16 offsets. Only expand boundaries inside a field or a surrogate pair. */
export function printHeaderSelection(text: string, start: number, end: number) {
  if (!validSelection(text, start, end)) return
  const inside = (offset: number) => offset > 0 && (text.codePointAt(offset - 1) ?? 0) > 0xffff
  if (start === end) {
    end = fieldAt(text, end - 1)?.end ?? (inside(end) ? end + 1 : end)
    start = end
  } else {
    start = fieldAt(text, start)?.start ?? (inside(start) ? start - 1 : start)
    end = fieldAt(text, end - 1)?.end ?? (inside(end) ? end + 1 : end)
  }
  return { start, end }
}
function replace(text: string, from: number, to: number, value: string): Edit {
  const { start, end } = printHeaderSelection(text, from, to)!
  return { text: text.slice(0, start) + value + text.slice(end), caret: start + value.length }
}
export function insertPrintHeaderSymbol(text: string, offset: number, value: unknown, end = offset): Edit | undefined {
  if (!validSelection(text, offset, end) || typeof value !== 'string' || !printHeaderSymbols.some(option => option.value === value)) return
  return replace(text, offset, end, value)
}
/** Keep ordinary text edits in the native textarea, including composition and undo. */
export function printHeaderFieldInput(text: string, start: number, end: number, type: string, data: string | null): Edit | undefined {
  if (!validSelection(text, start, end)) return
  const backward = type === 'deleteContentBackward'
  const deletion = backward || type === 'deleteContentForward'
  if (start === end && deletion) {
    const field = fieldAt(text, backward ? start - 1 : start)
    return field && replace(text, field.start, field.end, '')
  }
  const left = fieldAt(text, start), right = fieldAt(text, end - 1)
  if ((!left || left.start === start) && (!right || right.end === end)) return
  if (deletion || type === 'deleteByCut') return replace(text, start, end, '')
  if (type === 'insertText' && data !== null) return replace(text, start, end, data)
  if (type === 'insertLineBreak') return replace(text, start, end, '\n')
}
