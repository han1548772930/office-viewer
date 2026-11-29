import type { SheetTableConditionInfo } from '../../domain/model.ts'
import { TABLE_CONDITION_LIMITS, TABLE_DATE_RELATIVE_COMPARISONS, normalizeSheetTableConditionInfo } from './sheet-table-condition.ts'

export interface SheetTableConditionDraft {
  type: 'string' | 'number' | 'date' | 'logic'
  compare: string
  first: string
  second: string
  dateInput: 'calendar' | 'iso'
  anchor: 'current' | 'fixed'
  anchorInput: string
  children: SheetTableConditionDraft[]
}
export function sheetTableConditionDraft(info?: SheetTableConditionInfo): SheetTableConditionDraft {
  const draft: SheetTableConditionDraft = { type: info?.conditionType ?? 'string', compare: info?.compareType ?? 'equal', first: '', second: '',
    dateInput: 'calendar', anchor: 'current', anchorInput: '', children: [] }
  if (!info) return draft
  if (info.conditionType === 'logic') draft.children = info.expectedValue.map(sheetTableConditionDraft)
  else if ('expectedValue' in info && info.expectedValue !== undefined) {
    const operands = Array.isArray(info.expectedValue) ? info.expectedValue : [info.expectedValue]
    draft.first = String(operands[0] ?? ''); draft.second = String(operands[1] ?? '')
    if (info.conditionType === 'date' && operands.some(value => !/^\d{4}-\d{2}-\d{2}$/.test(String(value)) || /^1900-(?:02-29|01-00)/.test(String(value)))) draft.dateInput = 'iso'
  }
  if (info.conditionType === 'date' && info.anchorTime !== undefined) {
    draft.anchor = 'fixed'
    const date = new Date(info.anchorTime), pad = (value: number) => String(value).padStart(2, '0')
    draft.anchorInput = `${String(date.getFullYear()).padStart(4, '0')}-${pad(date.getMonth() + 1)}-${pad(date.getDate())}T${pad(date.getHours())}:${pad(date.getMinutes())}:${pad(date.getSeconds())}.${String(date.getMilliseconds()).padStart(3, '0')}`
  }
  return draft
}
export function tableConditionDraftIsRelative(draft: SheetTableConditionDraft): boolean {
  return draft.type === 'date' && TABLE_DATE_RELATIVE_COMPARISONS.some(value => value === draft.compare)
}
export function sheetTableConditionInfoFromDraft(draft: SheetTableConditionDraft): SheetTableConditionInfo {
  let count = 0
  const prepare = (node: SheetTableConditionDraft, depth = 0): unknown => {
    if (++count > TABLE_CONDITION_LIMITS.nodes || depth > TABLE_CONDITION_LIMITS.depth) throw new RangeError('条件组合超过节点或深度预算。')
    if (node.type === 'logic') {
      if (node.children.length < 2 || node.children.length > TABLE_CONDITION_LIMITS.children) throw new RangeError('逻辑组合须包含2至16个子条件。')
      return { conditionType: 'logic', compareType: node.compare, expectedValue: node.children.map(child => prepare(child, depth + 1)) }
    }
    const interval = node.compare === 'between' || node.compare === 'notBetween'
    if (node.type === 'number') {
      if (node.compare === 'above' || node.compare === 'below') return { conditionType: 'number', compareType: node.compare }
      const number = (text: string) => { if (!text.trim() || !Number.isFinite(Number(text))) throw new TypeError('请输入有效的数字比较值。'); return Number(text) }
      return { conditionType: 'number', compareType: node.compare, expectedValue: interval ? [number(node.first), number(node.second)] : number(node.first) }
    }
    if (node.type === 'date') {
      const relative = tableConditionDraftIsRelative(node), calendar = /^[qm]\d+$/.test(node.compare)
      const anchorTime = relative && node.anchor === 'fixed' ? Date.parse(node.anchorInput) : undefined
      if (relative && node.anchor === 'fixed' && (!node.anchorInput || !Number.isFinite(anchorTime))) throw new TypeError('请选择有效的固定参考时间。')
      return { conditionType: 'date', compareType: node.compare, ...(!relative && !calendar ? { expectedValue: interval ? [node.first, node.second] : node.first } : {}),
        ...(anchorTime === undefined ? {} : { anchorTime }) }
    }
    return { conditionType: 'string', compareType: node.compare, expectedValue: node.first }
  }
  return normalizeSheetTableConditionInfo(prepare(draft))
}
