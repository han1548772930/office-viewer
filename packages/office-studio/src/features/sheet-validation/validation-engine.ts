import { SheetDataValidationTypes, isSheetDataValidationType, isSheetListValidation } from '../../domain/sheet-validation-types.ts'
import type {
  CellRange,
  CellScalar,
  SheetDataValidationErrorStyle,
  SheetDataValidationOperator,
  SheetDataValidationRule,
  SheetDataValidationType,
  SpreadsheetSheet,
  WorkbookModel,
} from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { formulaHasArrayShape } from '../formula/formula-engine.ts'
import { parseFormula } from '../formula/formula-parser.ts'
import { isFormulaError, type FormulaNode } from '../formula/formula-types.ts'
import { reanchorSheetDataValidationRule, sheetValidationFormulaAnchor, sheetValidationFormulaAt } from './validation-formulas.ts'
import { parseTimelineDate } from '../slicer/timeline-date.ts'
import { normalizeSheetCheckboxValue, sheetCheckboxRuleValues } from './validation-checkbox.ts'
import { sheetValidationCellValue, sheetValidationFormulaReference, sheetValidationFormulaValue, type SheetValidationSourceReader } from './validation-value-read.ts'
import { resolveSheetCellStyle } from '../sheet-workbench/sheet-style-inheritance.ts'
import { formatSheetValue } from '../sheet-workbench/sheet-number-format.ts'

export interface SheetValidationPosition { row: number; column: number }

export interface SheetValidationIssue extends SheetValidationPosition {
  ruleId: string
  type: SheetDataValidationType
  value: CellScalar
  severity: SheetDataValidationErrorStyle
  title: string
  message: string
}

export interface SheetValidationResult {
  valid: boolean
  blocked: boolean
  issues: SheetValidationIssue[]
}

export interface SheetDataValidationOptions {
  allowBlank?: boolean
  showDropDown?: boolean
  showErrorMessage?: boolean
  error?: string
  errorTitle?: string
  errorStyle?: SheetDataValidationErrorStyle
  showInputMessage?: boolean
  prompt?: string
  promptTitle?: string
  renderMode?: SheetDataValidationRule['renderMode']
}

export type SheetDataValidationDraft = Omit<SheetDataValidationRule, 'id' | 'ranges'> & { id?: string }

const DATA_VALIDATION_OPERATORS: readonly SheetDataValidationOperator[] = [
  'between', 'equal', 'greaterThan', 'greaterThanOrEqual', 'lessThan', 'lessThanOrEqual', 'notBetween', 'notEqual',
]

export function createSheetDataValidationRule(
  draft: SheetDataValidationDraft,
  ranges: readonly CellRange[],
  previous?: SheetDataValidationRule,
): SheetDataValidationRule {
  if (!isSheetDataValidationType(draft.type)) throw new TypeError('数据验证类型无效。')
  if (!ranges.length || ranges.some(range => !isValidRange(range))) throw new RangeError('请选择有效的数据验证区域。')
  if (draft.operator !== undefined && !DATA_VALIDATION_OPERATORS.includes(draft.operator)) throw new TypeError('数据验证条件无效。')
  if (requiresFormula1(draft.type, draft.operator) && !draft.formula1?.trim()) throw new TypeError('此数据验证类型需要规则值。')
  if (draft.type !== SheetDataValidationTypes.Any && requiresFormula2(draft.operator) && !draft.formula2?.trim()) throw new TypeError('此比较条件需要第二个规则值。')
  validateRuleSettings(draft, previous)
  return {
    ...cloneModel(draft),
    id: draft.id?.trim() || crypto.randomUUID(),
    ranges: mergeRanges(ranges),
    allowBlank: draft.allowBlank ?? true,
    showDropDown: draft.showDropDown ?? true,
    showErrorMessage: draft.showErrorMessage ?? true,
    errorStyle: draft.errorStyle ?? 'stop',
    showInputMessage: draft.showInputMessage ?? false,
    renderMode: draft.renderMode ?? 'arrow',
  }
}

export function applySheetDataValidationRule(sheet: SpreadsheetSheet, rule: SheetDataValidationRule): void {
  const existingRules = sheet.dataValidations ?? []
  const sameRule = existingRules.find(existing => existing.id === rule.id)
  const retainedRanges = sameRule?.ranges.flatMap(range => subtractRanges(range, rule.ranges)) ?? []
  const updatedRule = reanchorSheetDataValidationRule(rule, mergeRanges(rule.ranges))
  const next = existingRules.flatMap(existing => {
    if (existing.id === rule.id) {
      return retainedRanges.length ? [{ ...reanchorSheetDataValidationRule(existing, retainedRanges), id: crypto.randomUUID() }] : []
    }
    const ranges = existing.ranges.flatMap(range => subtractRanges(range, rule.ranges))
    return ranges.length ? [reanchorSheetDataValidationRule(existing, ranges)] : []
  })
  sheet.dataValidations = [...next, updatedRule]
}

export function replaceSheetDataValidationRule(sheet: SpreadsheetSheet, rule: SheetDataValidationRule): void {
  sheet.dataValidations = (sheet.dataValidations ?? []).filter(existing => existing.id !== rule.id)
  applySheetDataValidationRule(sheet, rule)
}

export function removeSheetDataValidationRule(sheet: SpreadsheetSheet, ruleId: string): boolean {
  const existingRules = sheet.dataValidations ?? []
  const nextRules = existingRules.filter(rule => rule.id !== ruleId)
  if (nextRules.length === existingRules.length) return false
  sheet.dataValidations = nextRules
  return true
}

export function clearSheetDataValidationRanges(sheet: SpreadsheetSheet, ranges: readonly CellRange[]): void {
  clearSheetDataValidation(sheet, ranges)
}

export function clearSheetDataValidationTypes(
  sheet: SpreadsheetSheet,
  ranges: readonly CellRange[],
  types: readonly SheetDataValidationType[],
): void {
  if (types.length === 0) throw new RangeError('请选择要清除的数据验证类型。')
  clearSheetDataValidation(sheet, ranges, new Set(types))
}

function clearSheetDataValidation(
  sheet: SpreadsheetSheet,
  ranges: readonly CellRange[],
  types?: ReadonlySet<SheetDataValidationType>,
): void {
  sheet.dataValidations = (sheet.dataValidations ?? []).flatMap(rule => {
    if (types && !types.has(rule.type)) return [rule]
    const remaining = rule.ranges.flatMap(range => subtractRanges(range, ranges))
    return remaining.length ? [reanchorSheetDataValidationRule(rule, remaining)] : []
  })
}

export function dataValidationsAt(sheet: SpreadsheetSheet, row: number, column: number): SheetDataValidationRule[] {
  return (sheet.dataValidations ?? []).filter(rule => rule.ranges.some(range => contains(range, row, column)))
}

export function validateSheetDataValidationChanges(
  workbook: WorkbookModel,
  sheetId: string,
  positions: readonly SheetValidationPosition[],
  canReadSource?: SheetValidationSourceReader,
  region = 'zh-CN',
): SheetValidationResult {
  const sheet = workbook.sheets.find(item => item.id === sheetId)
  if (!sheet) throw new Error(`Worksheet not found: ${sheetId}`)
  const optionValues = new Map<SheetDataValidationRule, ReadonlySet<string>>()
  const optionsForRule = (rule: SheetDataValidationRule): ReadonlySet<string> => {
    const cached = optionValues.get(rule)
    if (cached) return cached
    const normalize = rule.type === SheetDataValidationTypes.Checkbox ? normalizeSheetCheckboxValue : normalizeListValue
    const values = new Set(sheetDataValidationOptions(rule, workbook, sheet.id, canReadSource, region).map(normalize))
    optionValues.set(rule, values)
    return values
  }
  const issues = positions.flatMap(position => {
    const cell = sheet.cells[`${position.row}:${position.column}`]
    return dataValidationsAt(sheet, position.row, position.column)
      .filter(rule => !isValidValue(rule, workbook, sheet, position.row, position.column, optionsForRule, canReadSource))
      .map(rule => toIssue(rule, cell?.value ?? null, position))
  })
  return { valid: issues.length === 0, blocked: issues.some(issue => issue.severity === 'stop'), issues }
}

export function sheetDataValidationOptions(
  rule: SheetDataValidationRule,
  workbook: WorkbookModel,
  sheetId: string,
  canReadSource?: SheetValidationSourceReader,
  region = 'zh-CN',
): string[] {
  if (rule.type === SheetDataValidationTypes.Checkbox) {
    const values = sheetCheckboxRuleValues(rule, (formula, anchor) =>
      sheetValidationFormulaValue(formula, workbook, sheetId, anchor, canReadSource))
    return values ? [String(values.checked), String(values.unchecked)] : []
  }
  if (!isSheetListValidation(rule.type)) return []
  const inline = inlineListValues(rule.formula1 ?? '')
  if (inline) return inline
  const anchor = sheetValidationFormulaAnchor(rule)
  const values = new Set<string>()
  const source = sheetValidationFormulaReference(rule.formula1 ?? '', workbook, sheetId,
    anchor && { row: anchor.row, column: anchor.col }, canReadSource, (sheet, row, column, value) => {
      if (isFormulaError(value) || value === null || value === '') return
      const pattern = sheet && typeof value !== 'string'
        ? resolveSheetCellStyle(sheet, row, column, sheet.cells[`${row}:${column}`], workbook).numberFormat : undefined
      const formatted = pattern && !/^general$/i.test(pattern) ? formatSheetValue(value, pattern, workbook.date1904, region) : undefined
      values.add(formatted ?? String(value))
    })
  return isFormulaError(source) ? [] : [...values]
}

export function validationPromptForCell(sheet: SpreadsheetSheet, row: number, column: number): { title: string; message: string } | undefined {
  const rule = dataValidationsAt(sheet, row, column).find(item => item.showInputMessage && (item.prompt || item.promptTitle))
  if (!rule) return undefined
  return { title: rule.promptTitle ?? '数据验证', message: rule.prompt ?? '' }
}

function isValidValue(
  rule: SheetDataValidationRule,
  workbook: WorkbookModel,
  sheet: SpreadsheetSheet,
  row: number,
  column: number,
  optionsForRule: (rule: SheetDataValidationRule) => ReadonlySet<string>,
  canReadSource?: SheetValidationSourceReader,
): boolean {
  if (rule.type === SheetDataValidationTypes.Any) return true
  const actual = sheetValidationCellValue(workbook, sheet, row, column, canReadSource)
  if (isBlank(actual)) return rule.allowBlank !== false
  if (isFormulaError(actual)) return false

  if (rule.type === SheetDataValidationTypes.Checkbox) {
    return optionsForRule(rule).has(normalizeSheetCheckboxValue(actual))
  }
  if (isSheetListValidation(rule.type)) {
    const text = String(actual)
    const options = optionsForRule(rule)
    const containsOption = (value: string) => options.has(normalizeListValue(value))
    const selected = rule.type === SheetDataValidationTypes.ListMultiple ? parseValidationListCellItems(text, containsOption) : [text]
    if (!selected.length) return rule.allowBlank !== false && parseValidationListJson(text)?.length === 0
    return selected.every(containsOption)
  }
  if (rule.type === SheetDataValidationTypes.Custom) {
    const formula = rule.formula1?.trim()
    if (!formula) return false
    const shifted = sheetValidationFormulaAt(formula, rule, row, column)
    const result = sheetValidationFormulaValue(shifted, workbook, sheet.id, { row, column }, canReadSource)
    return !isFormulaError(result) && (result === true || (typeof result === 'number' && result !== 0))
  }

  const typedValue = validationValue(rule.type, actual, workbook.date1904)
  if (typedValue === undefined) return false
  if (!rule.operator) return true
  const first = evaluateOperand(rule.formula1 && sheetValidationFormulaAt(rule.formula1, rule, row, column), workbook, sheet.id, rule.type, { row, column }, canReadSource)
  const second = evaluateOperand(rule.formula2 && sheetValidationFormulaAt(rule.formula2, rule, row, column), workbook, sheet.id, rule.type, { row, column }, canReadSource)
  if (first === undefined || (requiresFormula2(rule.operator) && second === undefined)) return false
  return compareByOperator(typedValue, first, second, rule.operator ?? 'between')
}

function validationValue(type: SheetDataValidationType, value: CellScalar, date1904: boolean): number | undefined {
  if (type === SheetDataValidationTypes.TextLength) return String(value).length
  if (type === SheetDataValidationTypes.Date) return parseTimelineDate(value, date1904)?.serial
  if (type === SheetDataValidationTypes.Time) return timeFraction(value)
  if (type === SheetDataValidationTypes.Whole || type === SheetDataValidationTypes.Decimal) {
    const number = typeof value === 'number' ? value : typeof value === 'string' && value.trim() ? Number(value) : undefined
    if (typeof number !== 'number' || !Number.isFinite(number)) return undefined
    if (type === SheetDataValidationTypes.Whole && !Number.isInteger(number)) return undefined
    return number
  }
  return undefined
}

function evaluateOperand(value: string | undefined, workbook: WorkbookModel, sheetId: string, type: SheetDataValidationType,
  position: SheetValidationPosition, canReadSource?: SheetValidationSourceReader): number | undefined {
  if (value === undefined || !value.trim()) return undefined
  const expression = value.trim()
  const evaluated = sheetValidationFormulaValue(expression.startsWith('=') ? expression : `=${expression}`, workbook, sheetId, position, canReadSource)
  if (isFormulaError(evaluated)) {
    if (type === SheetDataValidationTypes.Date) return parseTimelineDate(expression, workbook.date1904)?.serial
    if (type === SheetDataValidationTypes.Time) return timeFraction(expression)
    return undefined
  }
  if (type === SheetDataValidationTypes.Date) return parseTimelineDate(evaluated, workbook.date1904)?.serial
  if (type === SheetDataValidationTypes.Time) return timeFraction(evaluated)
  return typeof evaluated === 'number' && Number.isFinite(evaluated) ? evaluated : undefined
}

function compareByOperator(actual: number, first: number, second: number | undefined, operator: SheetDataValidationOperator): boolean {
  switch (operator) {
    case 'between': return second !== undefined && actual >= Math.min(first, second) && actual <= Math.max(first, second)
    case 'notBetween': return second !== undefined && (actual < Math.min(first, second) || actual > Math.max(first, second))
    case 'equal': return actual === first
    case 'notEqual': return actual !== first
    case 'greaterThan': return actual > first
    case 'greaterThanOrEqual': return actual >= first
    case 'lessThan': return actual < first
    case 'lessThanOrEqual': return actual <= first
  }
}

function toIssue(rule: SheetDataValidationRule, value: CellScalar, position: SheetValidationPosition): SheetValidationIssue {
  return {
    ...position,
    ruleId: rule.id,
    type: rule.type,
    value,
    severity: rule.errorStyle ?? 'stop',
    title: rule.showErrorMessage !== false && rule.errorTitle ? rule.errorTitle : '数据验证未通过',
    message: rule.showErrorMessage !== false && rule.error ? rule.error : defaultErrorMessage(rule.type),
  }
}

function defaultErrorMessage(type: SheetDataValidationType): string {
  const labels: Record<SheetDataValidationType, string> = {
    any: '此单元格的内容违反了验证规则。',
    whole: '请输入符合整数条件的值。', decimal: '请输入符合数字条件的值。', textLength: '输入的文本长度不符合条件。',
    date: '请输入符合日期条件的值。', time: '请输入符合时间条件的值。', checkbox: '请输入复选框允许的值。',
    list: '请从列表中选择一个值。', listMultiple: '请从列表中选择允许的值。', custom: '输入值未通过自定义公式验证。',
  }
  return labels[type]
}

function isBlank(value: unknown): boolean { return value === null || value === undefined || value === '' }
function isValidRange(range: CellRange): boolean {
  return !!range && Number.isSafeInteger(range.startRow) && Number.isSafeInteger(range.startCol) && Number.isSafeInteger(range.endRow) && Number.isSafeInteger(range.endCol)
    && range.startRow >= 0 && range.startCol >= 0 && range.endRow >= range.startRow && range.endCol >= range.startCol
    && range.endRow < 1_048_576 && range.endCol < 16_384
}
function requiresFormula1(type: SheetDataValidationType, operator?: SheetDataValidationOperator): boolean {
  return isSheetListValidation(type) || type === SheetDataValidationTypes.Custom || (type !== SheetDataValidationTypes.Any && type !== SheetDataValidationTypes.Checkbox && operator !== undefined)
}
function requiresFormula2(operator?: SheetDataValidationOperator): boolean { return operator === 'between' || operator === 'notBetween' }
function contains(range: CellRange, row: number, column: number): boolean {
  return row >= range.startRow && row <= range.endRow && column >= range.startCol && column <= range.endCol
}
function normalizeListValue(value: string): string { return value.trim().toLocaleLowerCase() }

function timeFraction(value: CellScalar): number | undefined {
  // A clock widget can preserve a hidden date, and elapsed-time formats can exceed one day.
  // Operator comparisons retain the actual serial; an absent operator accepts any finite nonnegative time value.
  if (typeof value === 'number') return Number.isFinite(value) && value >= 0 ? value : undefined
  if (typeof value !== 'string') return undefined
  const parts = /^(\d{1,2}):(\d{2})(?::(\d{2}))?$/.exec(value.trim())
  if (!parts) return undefined
  const hours = Number(parts[1]), minutes = Number(parts[2]), seconds = Number(parts[3] ?? 0)
  if (hours > 23 || minutes > 59 || seconds > 59) return undefined
  return (hours * 3600 + minutes * 60 + seconds) / 86400
}

function inlineListValues(formula?: string): string[] | undefined {
  const value = formula?.trim()
  if (!value || value.startsWith('=')) return undefined
  return parseValidationListItems(value)
}

export function serializeValidationListItems(values: readonly string[]): string {
  return JSON.stringify(values.filter(Boolean))
}

export function parseValidationListItems(value: string): string[] {
  const formula = value.trim()
  return parseValidationListJson(formula) ?? parseValidationListCsv(formula.startsWith('"') && formula.endsWith('"') ? formula.slice(1, -1) : formula)
}

export function parseValidationListCellItems(value: string, containsOption?: (label: string) => boolean): string[] {
  const items = parseValidationListJson(value) ?? parseValidationListCsv(value)
  // Excel writes a native label as-is. A valid prior JSON or CSV selection keeps its interpretation.
  if (containsOption?.(value) && items.some(item => !containsOption(item))) return [value]
  return items
}

function parseValidationListJson(value: string): string[] | undefined {
  const text = value.trim()
  if (!text.startsWith('[') || !text.endsWith(']')) return undefined
  try {
    const parsed: unknown = JSON.parse(text)
    if (Array.isArray(parsed) && parsed.every((item): item is string => typeof item === 'string')) return parsed.filter(Boolean)
  } catch {
    // Older workbook and Office values use CSV.
  }
  return undefined
}

export function serializeValidationListCsv(values: readonly string[]): string {
  return values.map(value => /[,"\r\n]/.test(value) ? `"${value.replaceAll('"', '""')}"` : value).join(',')
}

export function parseValidationListCsv(content: string): string[] {
  const items: string[] = []
  let current = '', quoted = false
  for (let index = 0; index < content.length; index++) {
    const character = content[index]!
    if (character === '"' && content[index + 1] === '"' && (quoted || current.length > 0)) { current += '"'; index++; continue }
    if (character === '"' && (quoted || current.length === 0)) { quoted = !quoted; continue }
    if (character === ',' && !quoted) { items.push(current.trim()); current = ''; continue }
    current += character
  }
  items.push(current.trim())
  return items.filter(item => item.length > 0)
}

function validateRuleSettings(rule: SheetDataValidationDraft, previous?: SheetDataValidationRule): void {
  if (rule.id !== undefined && typeof rule.id !== 'string') throw new TypeError('数据验证标识必须是文本。')
  for (const key of ['formula1', 'formula2', 'errorTitle', 'error', 'promptTitle', 'prompt'] as const) {
    if (rule[key] !== undefined && typeof rule[key] !== 'string') throw new TypeError(`数据验证 ${key} 必须是文本。`)
  }
  for (const [key, maximum] of [['errorTitle', 32], ['promptTitle', 32], ['error', 255], ['prompt', 255]] as const) {
    const value = rule[key]
    if (value !== undefined && value !== previous?.[key] && value.length > maximum) throw new RangeError(`数据验证 ${key} 不能超过 ${maximum} 个字符。`)
  }
  for (const key of ['allowBlank', 'showDropDown', 'showErrorMessage', 'showInputMessage'] as const) {
    if (rule[key] !== undefined && typeof rule[key] !== 'boolean') throw new TypeError(`数据验证 ${key} 必须是布尔值。`)
  }
  if (rule.errorStyle !== undefined && !['stop', 'warning', 'info'].includes(rule.errorStyle)) throw new TypeError('数据验证错误样式无效。')
  if (rule.renderMode !== undefined && !['text', 'arrow', 'custom'].includes(rule.renderMode)) throw new TypeError('数据验证显示方式无效。')
  if (rule.metadata !== undefined && (!rule.metadata || typeof rule.metadata !== 'object' || Array.isArray(rule.metadata))) throw new TypeError('数据验证扩展数据无效。')
  if (rule.formulaAnchor !== undefined && (!rule.formulaAnchor || !Number.isSafeInteger(rule.formulaAnchor.row)
    || !Number.isSafeInteger(rule.formulaAnchor.col) || rule.formulaAnchor.row < 0 || rule.formulaAnchor.row >= 1_048_576
    || rule.formulaAnchor.col < 0 || rule.formulaAnchor.col >= 16_384)) throw new TypeError('数据验证公式起点无效。')
  if (rule.type === SheetDataValidationTypes.Any) return
  if (rule.type === SheetDataValidationTypes.Checkbox && rule.formula1 !== undefined && rule.formula2 !== undefined && rule.formula1 === rule.formula2) {
    throw new TypeError('复选框的勾选值和未勾选值必须不同。')
  }
  const retainedFormula = (field: 'formula1' | 'formula2') => previous !== undefined && (previous.type === rule.type || field === 'formula1'
    && previous.type.startsWith('list') && rule.type.startsWith('list'))
    && previous.operator === rule.operator && previous[field] === rule[field]
  if (!retainedFormula('formula1') && (rule.type === SheetDataValidationTypes.Custom || (isSheetListValidation(rule.type) && rule.formula1?.trim().startsWith('=')))) {
    validateFormula(rule.formula1!, isSheetListValidation(rule.type))
  }
  for (const field of ['formula1', 'formula2'] as const) {
    const formula = field === 'formula1' || requiresFormula2(rule.operator) ? rule[field] : undefined
    if (!retainedFormula(field) && formula?.trim().startsWith('=')) validateFormula(formula, false)
  }
}

function validateFormula(formula: string, allowListReferenceFunctions: boolean): void {
  const node = parseFormula(formula)
  if (allowListReferenceFunctions && !formulaHasArrayShape(node)) {
    const functions = collectFormulaFunctions(node)
    if (functions.length && !functions.includes('IF')) throw new TypeError('下拉列表公式仅支持区域引用或返回数组的公式。')
  }
}

function collectFormulaFunctions(node: FormulaNode): string[] {
  if (node.kind === 'function') return [node.name.toUpperCase(), ...node.arguments.flatMap(collectFormulaFunctions)]
  if (node.kind === 'unary') return collectFormulaFunctions(node.operand)
  if (node.kind === 'binary') return [...collectFormulaFunctions(node.left), ...collectFormulaFunctions(node.right)]
  return []
}

function subtractRanges(source: CellRange, cuts: readonly CellRange[]): CellRange[] {
  return cuts.reduce<CellRange[]>((ranges, cut) => ranges.flatMap(range => subtractRange(range, cut)), [source])
}

function subtractRange(source: CellRange, cut: CellRange): CellRange[] {
  const top = Math.max(source.startRow, cut.startRow), left = Math.max(source.startCol, cut.startCol)
  const bottom = Math.min(source.endRow, cut.endRow), right = Math.min(source.endCol, cut.endCol)
  if (top > bottom || left > right) return [source]
  const result: CellRange[] = []
  if (source.startRow < top) result.push({ ...source, endRow: top - 1 })
  if (bottom < source.endRow) result.push({ ...source, startRow: bottom + 1 })
  if (source.startCol < left) result.push({ startRow: top, endRow: bottom, startCol: source.startCol, endCol: left - 1 })
  if (right < source.endCol) result.push({ startRow: top, endRow: bottom, startCol: right + 1, endCol: source.endCol })
  return result
}

function mergeRanges(ranges: readonly CellRange[]): CellRange[] {
  const result: CellRange[] = []
  for (const range of ranges) {
    if (!result.some(existing => sameRange(existing, range))) result.push({ ...range })
  }
  return result
}

function sameRange(left: CellRange, right: CellRange): boolean {
  return left.startRow === right.startRow && left.endRow === right.endRow && left.startCol === right.startCol && left.endCol === right.endCol
}
