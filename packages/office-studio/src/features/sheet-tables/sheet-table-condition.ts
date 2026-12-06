import type { CellRange, SheetTableConditionInfo, SpreadsheetCell, SpreadsheetSheet, WorkbookModel } from '../../domain/model.ts'
import { normalizeSheetCellValueType } from '../../domain/sheet-cell-value.ts'
import type { SheetFilterDataRows } from '../sheet-sort-filter/sheet-filter-column.ts'
import { sheetTableFilterText, SHEET_TABLE_FILTER_EMPTY_VALUE } from '../sheet-sort-filter/sheet-filter-table-text.ts'
import { compileSheetFilterWildcard } from '../sheet-sort-filter/sheet-filter-wildcard.ts'
import { excelSerialToDateTimeParts } from '../sheet-workbench/number-format-engine/serial-date.ts'
import { DateSystem } from '../sheet-workbench/number-format-engine/date-system.ts'
import { conditionalFormatUtf8Size } from '../conditional-formatting/conditional-format-source-budget.ts'

export const TABLE_STRING_COMPARISONS = ['equal', 'notEqual', 'contains', 'notContains', 'startsWith', 'notStartsWith', 'endsWith', 'notEndsWith'] as const
const TABLE_RANK_COMPARISONS = ['topN', 'bottomN', 'topPercent', 'bottomPercent'] as const
export const TABLE_NUMBER_COMPARISONS = ['equal', 'notEqual', 'greaterThan', 'greaterThanOrEqual', 'lessThan', 'lessThanOrEqual', 'between', 'notBetween', 'above', 'below', ...TABLE_RANK_COMPARISONS] as const
export const TABLE_DATE_RELATIVE_COMPARISONS = ['today', 'yesterday', 'tomorrow', 'thisWeek', 'lastWeek', 'nextWeek', 'thisMonth', 'lastMonth', 'nextMonth',
  'thisQuarter', 'lastQuarter', 'nextQuarter', 'thisYear', 'lastYear', 'nextYear', 'yearToDate'] as const
export const TABLE_DATE_COMPARISONS = ['equal', 'notEqual', 'after', 'afterOrEqual', 'before', 'beforeOrEqual', 'between', 'notBetween',
  ...TABLE_DATE_RELATIVE_COMPARISONS, 'q1', 'q2', 'q3', 'q4', 'm1', 'm2', 'm3', 'm4', 'm5', 'm6', 'm7', 'm8', 'm9', 'm10', 'm11', 'm12'] as const
export const TABLE_CONDITION_LIMITS = { depth: 8, nodes: 128, children: 16, textBytes: 1_048_576 } as const
const object = (value: unknown): value is Record<string, unknown> => !!value && typeof value === 'object' && !Array.isArray(value) && !(value instanceof Date)
const contains = <T extends string>(items: readonly T[], value: unknown): value is T => typeof value === 'string' && items.some(item => item === value)
export const isSheetTableRankComparison = (value: unknown): value is (typeof TABLE_RANK_COMPARISONS)[number] => contains(TABLE_RANK_COMPARISONS, value)
const between = (operator: string) => operator === 'between' || operator === 'notBetween'
const isRelative = (operator: string) => contains(TABLE_DATE_RELATIVE_COMPARISONS, operator)
const pad = (value: number, length = 2) => String(value).padStart(length, '0')

function localDateText(date: Date): string {
  if (!Number.isFinite(date.getTime())) throw new TypeError('日期比较值无效。')
  return `${pad(date.getFullYear(), 4)}-${pad(date.getMonth() + 1)}-${pad(date.getDate())}T${pad(date.getHours())}:${pad(date.getMinutes())}:${pad(date.getSeconds())}.${pad(date.getMilliseconds(), 3)}`
}
function strictDateText(value: unknown): string {
  const text = value instanceof Date ? localDateText(value) : value
  if (typeof text !== 'string' || !/^\d{4}-\d{2}-\d{2}(?:T\d{2}:\d{2}(?::\d{2}(?:\.\d{1,9})?)?(?:Z|[+-]\d{2}:\d{2})?)?$/.test(text)) throw new TypeError('日期须为有效的ISO日期或日期时间。')
  const match = /^(\d{4})-(\d{2})-(\d{2})(?:T(\d{2}):(\d{2})(?::(\d{2})(?:\.(\d+))?)?)?/.exec(text)!
  const year = Number(match[1]), month = Number(match[2]), day = Number(match[3]), hour = Number(match[4] ?? 0), minute = Number(match[5] ?? 0), second = Number(match[6] ?? 0)
  const date = new Date(0); date.setUTCFullYear(year, month - 1, day); date.setUTCHours(0, 0, 0, 0)
  const compatibility = year === 1900 && (month === 2 && day === 29 || month === 1 && day === 0)
  if (year < 1 || year > 9999 || hour > 23 || minute > 59 || second > 59
    || !compatibility && (date.getUTCFullYear() !== year || date.getUTCMonth() + 1 !== month || date.getUTCDate() !== day)
    || /[Z+-]\d?/.test(text.slice(10)) && (!Number.isFinite(Date.parse(text)) || compatibility)) throw new RangeError('日期、时间或时区无效。')
  return text
}
function finiteNumber(value: unknown): number {
  if (typeof value !== 'number' || !Number.isFinite(value)) throw new TypeError('数值比较须提供有限数值。')
  return Object.is(value, -0) ? 0 : value
}

/** One bounded JSON contract is used by public calls, internal snapshots and the UI. */
export function normalizeSheetTableConditionInfo(value: unknown): SheetTableConditionInfo {
  let nodes = 0
  const visit = (source: unknown, depth: number): SheetTableConditionInfo => {
    if (++nodes > TABLE_CONDITION_LIMITS.nodes || depth > TABLE_CONDITION_LIMITS.depth) throw new RangeError('表格条件组合超过深度或节点预算。')
    if (!object(source) || Object.keys(source).some(key => !['conditionType', 'compareType', 'expectedValue', 'anchorTime'].includes(key))) throw new TypeError('表格条件对象包含无效字段。')
    const { conditionType, expectedValue } = source
    let { compareType } = source
    if (conditionType === 'logic') {
      if (compareType !== 'and' && compareType !== 'or' || source.anchorTime !== undefined || !Array.isArray(expectedValue)
        || expectedValue.length < 2 || expectedValue.length > TABLE_CONDITION_LIMITS.children) throw new TypeError('逻辑条件须以AND或OR连接2至16个条件。')
      return { conditionType, compareType, expectedValue: Array.from(expectedValue, child => visit(child, depth + 1)) }
    }
    if (conditionType === 'string') {
      if (!contains(TABLE_STRING_COMPARISONS, compareType) || typeof expectedValue !== 'string' || source.anchorTime !== undefined) throw new TypeError('文本条件或比较值无效。')
      if (conditionalFormatUtf8Size(expectedValue, TABLE_CONDITION_LIMITS.textBytes) > TABLE_CONDITION_LIMITS.textBytes) throw new RangeError('文本条件超过1MiB字节预算。')
      return { conditionType, compareType, expectedValue }
    }
    if (conditionType === 'number') {
      if (!contains(TABLE_NUMBER_COMPARISONS, compareType) || source.anchorTime !== undefined) throw new TypeError('数字条件无效。')
      if (compareType === 'above' || compareType === 'below') {
        if (expectedValue !== undefined) finiteNumber(expectedValue)
        return { conditionType, compareType }
      }
      if (compareType === 'between' || compareType === 'notBetween') {
        if (!Array.isArray(expectedValue) || expectedValue.length !== 2) throw new TypeError('区间条件须提供两个数值。')
        const first = finiteNumber(expectedValue[0]), second = finiteNumber(expectedValue[1])
        return { conditionType, compareType, expectedValue: [Math.min(first, second), Math.max(first, second)] }
      }
      const expected = finiteNumber(expectedValue)
      if (isSheetTableRankComparison(compareType)) {
        const maximum = compareType.endsWith('Percent') ? 100 : 1_048_576
        if (!Number.isSafeInteger(expected) || expected < 1 || expected > maximum) throw new RangeError(`排名筛选须为 1 至 ${maximum} 的整数。`)
      }
      return { conditionType, compareType, expectedValue: expected }
    }
    if (conditionType === 'date') {
      if (compareType === 'quarter' || compareType === 'month') {
        if (typeof expectedValue !== 'string' || !(compareType === 'quarter' ? /^q[1-4]$/ : /^m(?:[1-9]|1[0-2])$/).test(expectedValue)) throw new TypeError('请选择有效的季度或月份。')
        compareType = expectedValue
      }
      if (!contains(TABLE_DATE_COMPARISONS, compareType)) throw new TypeError('日期条件无效。')
      if (source.anchorTime !== undefined && (typeof source.anchorTime !== 'number' || !Number.isFinite(source.anchorTime) || Math.abs(source.anchorTime) > 8.64e15)) throw new RangeError('日期参考时间无效。')
      const anchor = source.anchorTime === undefined ? {} : { anchorTime: source.anchorTime }
      if (isRelative(compareType) || /^[qm]\d+$/.test(compareType)) {
        if (source.compareType !== 'quarter' && source.compareType !== 'month' && expectedValue !== undefined) throw new TypeError('相对日期或固定月份条件不能包含绝对比较值。')
        return { conditionType, compareType, ...anchor }
      }
      if (between(compareType)) {
        if (!Array.isArray(expectedValue) || expectedValue.length !== 2) throw new TypeError('日期区间须提供两个日期。')
        return { conditionType, compareType, expectedValue: [strictDateText(expectedValue[0]), strictDateText(expectedValue[1])], ...anchor }
      }
      return { conditionType, compareType, expectedValue: strictDateText(expectedValue), ...anchor }
    }
    throw new TypeError('未知的表格条件类型。')
  }
  return visit(value, 0)
}

export interface SheetTableConditionContext {
  sheet: SpreadsheetSheet
  range: CellRange
  column: number
  dataRows?: SheetFilterDataRows
  workbook?: WorkbookModel
  /** One epoch timestamp is captured for a whole refresh; absent anchors remain live rules. */
  now?: number
}
export function sheetTableConditionNumber(cell: SpreadsheetCell | undefined): number | null {
  if (!cell || cell.metadata?.publicBody != null || !!cell.richText?.length) return null
  if (cell.value === null && cell.metadata?.publicTableValueMissing === true) return Number.NaN
  if (typeof cell.metadata?.error === 'string' || normalizeSheetCellValueType(cell.formula ? cell.cachedDataType ?? cell.dataType : cell.dataType) === 'error') return Number.NaN
  return Number(cell.value)
}
function stringConditionValue(cell: SpreadsheetCell | undefined): string {
  if (cell?.value === null && cell.metadata?.publicTableValueMissing === true && cell.metadata?.publicBody == null) return 'undefined'
  const value = sheetTableFilterText(cell)
  if (value === SHEET_TABLE_FILTER_EMPTY_VALUE && (!cell || cell.value === null && cell.metadata?.publicTableValueNull !== true && cell.metadata?.publicBody == null)) return 'null'
  return value
}
function calendarSerial(year: number, month: number, day: number, date1904: boolean): number {
  if (!date1904 && year === 1900 && month === 1 && day === 0) return 0
  const date = new Date(0); date.setUTCFullYear(year, month - 1, day); date.setUTCHours(0, 0, 0, 0)
  return timestampSerial(date.getTime(), date1904)
}
function timestampSerial(timestamp: number, date1904: boolean): number {
  return (timestamp - (date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 31))) / 86_400_000
    + (!date1904 && timestamp >= Date.UTC(1900, 2, 1) ? 1 : 0)
}
export function sheetTableDateOperandSerial(text: string, date1904 = false): number {
  const value = strictDateText(text), compatibility = /^1900-(?:02-29|01-00)(?:T|$)/.test(value)
  if (compatibility) {
    if (date1904) return Number.NaN
    const time = /T(\d{2}):(\d{2})(?::(\d{2})(?:\.(\d+))?)?/.exec(value)
    return (value.startsWith('1900-02-29') ? 60 : 0) + (Number(time?.[1] ?? 0) * 3600 + Number(time?.[2] ?? 0) * 60 + Number(time?.[3] ?? 0) + Number(`0.${time?.[4] ?? 0}`)) / 86400
  }
  const parts = /^(\d{4})-(\d{2})-(\d{2})(?:T(\d{2}):(\d{2})(?::(\d{2})(?:\.(\d+))?)?)?/.exec(value)!
  const zone = /(Z|([+-])(\d{2}):(\d{2}))$/.exec(value)
  if (zone) {
    const midnight = new Date(0); midnight.setUTCFullYear(Number(parts[1]), Number(parts[2]) - 1, Number(parts[3])); midnight.setUTCHours(0, 0, 0, 0)
    const offset = zone[1] === 'Z' ? 0 : (zone[2] === '-' ? -1 : 1) * (Number(zone[3]) * 60 + Number(zone[4]))
    const integerTimestamp = midnight.getTime() + (Number(parts[4] ?? 0) * 3600 + Number(parts[5] ?? 0) * 60 + Number(parts[6] ?? 0)) * 1000 - offset * 60_000
    return timestampSerial(integerTimestamp, date1904) + Number(`0.${parts[7] ?? 0}`) / 86400
  }
  return calendarSerial(Number(parts[1]), Number(parts[2]), Number(parts[3]), date1904)
    + (Number(parts[4] ?? 0) * 3600 + Number(parts[5] ?? 0) * 60 + Number(parts[6] ?? 0) + Number(`0.${parts[7] ?? 0}`)) / 86400
}
function rankThreshold(values: readonly number[], size: number, bottom: boolean): number | undefined {
  const heap: number[] = []
  for (const item of values) {
    const value = bottom ? -item : item
    if (heap.length < size) {
      heap.push(value)
      let child = heap.length - 1
      while (child > 0) { const parent = (child - 1) >> 1; if (heap[parent]! <= heap[child]!) break; [heap[parent], heap[child]] = [heap[child]!, heap[parent]!]; child = parent }
    } else if (value > heap[0]!) {
      heap[0] = value; let parent = 0
      for (;;) { let child = parent * 2 + 1; if (child >= heap.length) break
        if (child + 1 < heap.length && heap[child + 1]! < heap[child]!) child++
        if (heap[parent]! <= heap[child]!) break; [heap[parent], heap[child]] = [heap[child]!, heap[parent]!]; parent = child }
    }
  }
  return heap[0] === undefined ? undefined : bottom ? -heap[0] : heap[0]
}
function ordinaryNumber(operator: string, value: number | null, expected: number, upper: number): boolean {
  switch (operator) {
    case 'equal': return value === expected
    case 'notEqual': return value !== expected
    case 'greaterThan': return Number(value) > expected
    case 'greaterThanOrEqual': return Number(value) >= expected
    case 'lessThan': return Number(value) < expected
    case 'lessThanOrEqual': return Number(value) <= expected
    case 'between': return Number(value) >= expected && Number(value) <= upper
    case 'notBetween': return Number(value) < expected || Number(value) > upper
  }
  return false
}

export function compileSheetTableCondition(source: unknown, context: SheetTableConditionContext): (cell: SpreadsheetCell | undefined) => boolean {
  const info = normalizeSheetTableConditionInfo(source), date1904 = context.workbook?.date1904 ?? false, now = context.now ?? Date.now()
  let numeric: number[] | undefined, average: number | undefined
  const thresholds = new Map<string, number | undefined>()
  const numbers = () => {
    if (!numeric) {
      numeric = []
      const rows = context.dataRows ?? { startRow: context.range.startRow + 1, endRow: context.range.endRow }
      for (let row = rows.startRow; row <= rows.endRow; row++) {
        const number = sheetTableConditionNumber(context.sheet.cells[`${row}:${context.column}`])
        if (number !== null && Number.isFinite(number)) numeric.push(number)
      }
      let mean = 0, count = 0
      for (const number of numeric) { count++; mean = mean * ((count - 1) / count) + number / count }
      average = count ? mean : undefined
    }
    return numeric
  }
  const compile = (node: SheetTableConditionInfo): ((cell: SpreadsheetCell | undefined) => boolean) => {
    if (node.conditionType === 'logic') {
      const children = node.expectedValue.map(compile)
      return node.compareType === 'and' ? cell => children.every(matches => matches(cell)) : cell => children.some(matches => matches(cell))
    }
    if (node.conditionType === 'string') {
      const mode = node.compareType === 'contains' || node.compareType === 'notContains' ? 'substring'
        : node.compareType === 'startsWith' || node.compareType === 'notStartsWith' ? 'prefix'
          : node.compareType === 'endsWith' || node.compareType === 'notEndsWith' ? 'suffix' : 'whole'
      const matches = compileSheetFilterWildcard(node.expectedValue, false, mode)
      const negate = node.compareType.startsWith('not')
      return cell => matches(stringConditionValue(cell)) !== negate
    }
    if (node.conditionType === 'number') {
      if (node.compareType === 'above' || node.compareType === 'below') {
        numbers(); const threshold = average
        return cell => { const value = sheetTableConditionNumber(cell); return value !== null && Number.isFinite(value) && threshold !== undefined
          && (node.compareType === 'above' ? value > threshold : value < threshold) }
      }
      if (isSheetTableRankComparison(node.compareType) && 'expectedValue' in node && typeof node.expectedValue === 'number') {
        const values = numbers(), bottom = node.compareType.startsWith('bottom')
        // ONLYOFFICE 9.4 SDK rank filters truncate percentage to a count, with at least one result.
        const size = Math.min(values.length, node.compareType.endsWith('Percent')
          ? Math.max(1, Math.floor(values.length * node.expectedValue / 100)) : node.expectedValue)
        const key = `${bottom}:${size}`
        if (!thresholds.has(key)) thresholds.set(key, rankThreshold(values, size, bottom))
        const threshold = thresholds.get(key)
        return cell => { const value = sheetTableConditionNumber(cell); return value !== null && Number.isFinite(value) && threshold !== undefined
          && (bottom ? value <= threshold : value >= threshold) }
      }
      const operand = 'expectedValue' in node ? node.expectedValue : 0
      const expected = Array.isArray(operand) ? operand[0] : operand
      const upper = Array.isArray(operand) ? operand[1] : expected
      return cell => ordinaryNumber(node.compareType, sheetTableConditionNumber(cell), expected, upper)
    }
    const operator = node.compareType
    const operands = node.expectedValue === undefined ? [] : Array.isArray(node.expectedValue) ? node.expectedValue : [node.expectedValue]
    const expected = operands.map(value => sheetTableDateOperandSerial(value, date1904))
    if (expected.some(value => !Number.isFinite(value))) throw new RangeError('比较日期不适用于当前工作簿日期系统。')
    let lower: number | undefined, upper: number | undefined
    if (isRelative(operator)) {
      const anchor = new Date(node.anchorTime ?? now), year = anchor.getFullYear(), month = anchor.getMonth() + 1, day = anchor.getDate()
      const start = calendarSerial(year, month, day, date1904)
      if (operator === 'today' || operator === 'yesterday' || operator === 'tomorrow') {
        const offset = operator === 'yesterday' ? -1 : operator === 'tomorrow' ? 1 : 0
        lower = start + offset; upper = lower + 1
      } else if (operator.endsWith('Week')) {
        lower = start - (anchor.getDay() + 6) % 7 + (operator === 'lastWeek' ? -7 : operator === 'nextWeek' ? 7 : 0); upper = lower + 7
      } else if (operator === 'yearToDate') {
        lower = calendarSerial(year, 1, 1, date1904)
        upper = start + (anchor.getHours() * 3600 + anchor.getMinutes() * 60 + anchor.getSeconds() + anchor.getMilliseconds() / 1000) / 86400
      } else {
        const unit = operator.endsWith('Month') ? 1 : operator.endsWith('Quarter') ? 3 : 12
        const origin = unit === 12 ? 1 : unit === 3 ? Math.floor((month - 1) / 3) * 3 + 1 : month
        const offset = operator.startsWith('last') ? -unit : operator.startsWith('next') ? unit : 0
        lower = calendarSerial(year, origin + offset, 1, date1904); upper = calendarSerial(year, origin + offset + unit, 1, date1904)
      }
    }
    return cell => {
      const serial = sheetTableConditionNumber(cell)
      if (serial === null || !Number.isFinite(serial)) return false
      const parts = excelSerialToDateTimeParts(serial, { dateSystem: date1904 ? DateSystem.Date1904 : DateSystem.Date1900 })
      if (!parts) return false
      if (isRelative(operator)) return lower !== undefined && upper !== undefined && serial >= lower && serial < upper
      if (/^q[1-4]$/.test(operator)) return Math.floor((parts.month - 1) / 3) + 1 === Number(operator.slice(1))
      if (/^m\d+$/.test(operator)) return parts.month === Number(operator.slice(1))
      const first = expected[0]!, last = expected[1] ?? first
      switch (operator) {
        case 'equal': return serial === first
        case 'notEqual': return serial !== first
        case 'after': return serial > first
        case 'afterOrEqual': return serial >= first
        case 'before': return serial < first
        case 'beforeOrEqual': return serial <= first
        case 'between': return serial >= first && serial <= last
        case 'notBetween': return serial < first || serial > last
      }
      return false
    }
  }
  return compile(info)
}
