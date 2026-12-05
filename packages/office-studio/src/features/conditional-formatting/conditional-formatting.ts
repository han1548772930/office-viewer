import type {
  CellRange,
  SheetConditionalFormatFormulaAnchor,
  SheetConditionalFormatOperator,
  SheetConditionalFormatRule,
  SheetConditionalFormatStyle,
  SpreadsheetSheet,
} from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { conditionalIconSequence } from './icon-set-config.ts'
import { conditionalFormatFormulaAnchor, reanchorConditionalFormatRule } from './conditional-format-formulas.ts'
import { parseFormula, readFormulaLexicalTokens } from '../formula/formula-parser.ts'

export interface ConditionalFormatDraft {
  ranges: CellRange[]
  formulaAnchor?: SheetConditionalFormatFormulaAnchor
  operator: SheetConditionalFormatOperator
  formula1: string
  formula2?: string
  style: SheetConditionalFormatStyle
  stopIfTrue?: boolean
}

export function addConditionalFormatRule(
  sheet: SpreadsheetSheet,
  draft: ConditionalFormatDraft,
  id: string,
): SpreadsheetSheet {
  validateDraft(draft)
  const rules = (sheet.conditionalFormats ?? []).map(cloneRule)
  const next: SheetConditionalFormatRule = {
    id,
    type: 'cellIs',
    ranges: draft.ranges.map(range => ({ ...range })),
    ...(draft.formulaAnchor ? { formulaAnchor: { ...draft.formulaAnchor } } : {}),
    operator: draft.operator,
    formula1: normalizeNumberFormula(draft.formula1),
    formula2: draft.formula2 === undefined ? undefined : normalizeNumberFormula(draft.formula2),
    style: { ...draft.style },
    priority: rules.length + 1,
    stopIfTrue: draft.stopIfTrue ?? false,
  }
  return { ...sheet, conditionalFormats: [...rules, next] }
}

export function updateConditionalFormatRule(
  sheet: SpreadsheetSheet,
  id: string,
  draft: ConditionalFormatDraft,
): SpreadsheetSheet {
  validateDraft(draft)
  const rules = sheet.conditionalFormats ?? []
  if (!rules.some(rule => rule.id === id)) throw new RangeError(`Unknown conditional format rule: ${id}`)
  return {
    ...sheet,
    conditionalFormats: rules.map(rule => rule.id === id ? reanchorConditionalFormatRule({
      ...rule,
      ranges: draft.ranges.map(range => ({ ...range })),
      formulaAnchor: draft.formulaAnchor ?? conditionalFormatFormulaAnchor(rule),
      operator: draft.operator,
      formula1: normalizeNumberFormula(draft.formula1),
      formula2: draft.formula2 === undefined ? undefined : normalizeNumberFormula(draft.formula2),
      style: { ...draft.style },
      stopIfTrue: draft.stopIfTrue ?? false,
    }, draft.ranges) : cloneRule(rule)),
  }
}

export function deleteConditionalFormatRule(sheet: SpreadsheetSheet, id: string): SpreadsheetSheet {
  const remaining = (sheet.conditionalFormats ?? []).filter(rule => rule.id !== id).map(cloneRule)
  if (remaining.length === (sheet.conditionalFormats ?? []).length) return sheet
  return { ...sheet, conditionalFormats: withPriorities(remaining) }
}

export function moveConditionalFormatRule(sheet: SpreadsheetSheet, id: string, targetIndex: number): SpreadsheetSheet {
  const rules = (sheet.conditionalFormats ?? []).map(cloneRule)
  const sourceIndex = rules.findIndex(rule => rule.id === id)
  if (sourceIndex < 0) throw new RangeError(`Unknown conditional format rule: ${id}`)
  if (!Number.isInteger(targetIndex) || targetIndex < 0 || targetIndex >= rules.length) {
    throw new RangeError('Conditional format priority is out of range')
  }
  const [rule] = rules.splice(sourceIndex, 1)
  rules.splice(targetIndex, 0, rule!)
  return { ...sheet, conditionalFormats: withPriorities(rules) }
}

export function evaluateConditionalFormatRule(rule: SheetConditionalFormatRule, value: unknown, scopeValues: readonly unknown[] = [], expressionMatches?: (formula: string) => boolean, formulaValue?: (formula: string) => unknown): boolean {
  if (rule.type === 'office') return false
  if (rule.type === 'containsText' || rule.type === 'notContainsText' || rule.type === 'beginsWith' || rule.type === 'endsWith' || rule.subType === 'text') {
    const text = String(value ?? '').toLocaleLowerCase()
    const target = String(rule.value ?? rule.formula1).toLocaleLowerCase()
    const operator = String(rule.operator ?? 'containsText')
    if (operator === 'containsBlanks') return text.trim().length === 0
    if (operator === 'notContainsBlanks') return text.trim().length > 0
    const isError = typeof value === 'string' && ['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A', '#SPILL!', '#CALC!'].includes(value) || typeof value === 'object' && value !== null && 'kind' in value && value.kind === 'error'
    if (operator === 'containsErrors') return isError
    if (operator === 'notContainsErrors') return !isError
    if (operator === 'equal') return text === target
    if (operator === 'notEqual') return text !== target
    if (!target) return false
    if (rule.type === 'notContainsText' || operator === 'notContainsText') return !text.includes(target)
    if (rule.type === 'beginsWith' || operator === 'beginsWith') return text.startsWith(target)
    if (rule.type === 'endsWith' || operator === 'endsWith') return text.endsWith(target)
    return text.includes(target)
  }
  if (rule.type === 'duplicateValues' || rule.type === 'uniqueValues') return false
  if (rule.type === 'top10' || rule.subType === 'rank') {
    if (typeof value !== 'number' || !Number.isFinite(value) || !scopeValues.length) return false
    const numeric = scopeValues.filter((item): item is number => typeof item === 'number' && Number.isFinite(item)).sort((a, b) => rule.isBottom ? a - b : b - a)
    const count = conditionalFormatRankCount(rule, numeric.length)
    const boundary = numeric[Math.min(count - 1, numeric.length - 1)]
    return boundary !== undefined && (rule.isBottom ? value <= boundary : value >= boundary)
  }
  if (rule.type === 'average' || rule.subType === 'average') {
    if (typeof value !== 'number' || !Number.isFinite(value) || !scopeValues.length) return false
    const numeric = scopeValues.filter((item): item is number => typeof item === 'number' && Number.isFinite(item))
    if (!numeric.length) return false
    const average = numeric.reduce((sum, item) => sum + item, 0) / numeric.length
    if (!Number.isFinite(average)) return false
    if (rule.operator === 'lessThanOrEqual') return value <= average
    if (rule.operator === 'greaterThanOrEqual') return value >= average
    if (rule.operator === 'equal') return value === average
    if (rule.operator === 'notEqual') return value !== average
    return rule.operator === 'lessThan' ? value < average : value > average
  }
  if (rule.type === 'expression' || rule.subType === 'formula') return expressionMatches?.(rule.formula1 || String(rule.value ?? '')) ?? false
  if (rule.type === 'timePeriod' || rule.subType === 'timePeriod') return evaluateTimePeriod(rule.operator, value)
  if (typeof value !== 'number' || !Number.isFinite(value)) return false
  const operand = (formula: string): number => {
    const normalized = formula.trim().replace(/^=/, '')
    const literal = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?$/.test(normalized) ? Number(normalized) : Number.NaN
    if (Number.isFinite(literal)) return literal
    const calculated = formulaValue?.(formula)
    return typeof calculated === 'number' && Number.isFinite(calculated) ? calculated : Number.NaN
  }
  const first = operand(rule.formula1)
  const second = rule.formula2 === undefined ? undefined : operand(rule.formula2)
  if (!Number.isFinite(first) || (rule.operator === 'between' || rule.operator === 'notBetween') && !Number.isFinite(second)) return false
  switch (rule.operator) {
    case 'equal': return value === first
    case 'notEqual': return value !== first
    case 'greaterThan': return value > first
    case 'greaterThanOrEqual': return value >= first
    case 'lessThan': return value < first
    case 'lessThanOrEqual': return value <= first
    case 'between': return value >= first && value <= second!
    case 'notBetween': return value < first || value > second!
    default: return false
  }
}

export interface ConditionalFormatVisualStyle extends SheetConditionalFormatStyle {
  dataBar?: { fraction: number; start: number; color: string; showValue: boolean; gradient: boolean; negative: boolean }
  icon?: { iconType: string; iconId: string; showValue: boolean }
}

export type ConditionalFormatScopeCell = { row: number; column: number; value: unknown }
export type ConditionalFormatScopeValues = {
  scoped: readonly unknown[]
  numeric: readonly number[]
  minimum?: number
  maximum?: number
  average?: number
  sorted?: readonly number[]
  counts?: ReadonlyMap<string, number>
  /** Prepared summaries do not retain a second copy of all source values. */
  numericCount?: number
  rankBoundary?: number
  percentiles?: ReadonlyMap<number, number>
}
export type ConditionalFormatScopeReader = (rule: SheetConditionalFormatRule) => ConditionalFormatScopeValues | undefined
const maxCachedScopeValues = 250_000

export function conditionalFormatReadsScope(rule: SheetConditionalFormatRule): boolean {
  const thresholdReadsScope = (config: { type: string } | undefined) => !config || ['min', 'max', 'autoMin', 'autoMax', 'percent', 'percentile'].includes(config.type)
  return rule.type === 'duplicateValues' || rule.type === 'uniqueValues' || rule.type === 'top10' || rule.type === 'average'
    || rule.type === 'dataBar' && (thresholdReadsScope(rule.config?.min) || thresholdReadsScope(rule.config?.max))
    || rule.type === 'colorScale' && !!rule.config?.thresholds?.some(item => thresholdReadsScope(item.value))
    || rule.type === 'iconSet' && !!rule.config?.icons?.slice(0, -1).some(icon => thresholdReadsScope(icon.value))
    || rule.subType === 'duplicateValues' || rule.subType === 'uniqueValues' || rule.subType === 'rank' || rule.subType === 'average'
}

function valuesInRule(rule: SheetConditionalFormatRule, cells: Iterable<ConditionalFormatScopeCell>): ConditionalFormatScopeValues | undefined {
  const scoped: unknown[] = [], numeric: number[] = []
  let hasCells = false
  for (const cell of cells) {
    hasCells = true
    if (!rule.ranges.some(range => contains(range, cell.row, cell.column))) continue
    scoped.push(cell.value)
    if (typeof cell.value === 'number' && Number.isFinite(cell.value)) numeric.push(cell.value)
  }
  return hasCells ? { scoped, numeric } : undefined
}

/** One render pass reuses range values and only reads source cells on demand. */
export function createConditionalFormatScopeReader(read: () => Iterable<ConditionalFormatScopeCell>): ConditionalFormatScopeReader {
  const byRule = new Map<SheetConditionalFormatRule, ConditionalFormatScopeValues | undefined>()
  let retained = 0
  return rule => {
    if (byRule.has(rule)) return byRule.get(rule)
    const value = valuesInRule(rule, read())
    // Include the lazy frequency map / sorted values in the retention budget.
    // Do not retain an additional positioned copy of the entire worksheet.
    const size = value ? value.scoped.length * 4 + value.numeric.length * 2 : 0
    if (retained + size <= maxCachedScopeValues) {
      byRule.set(rule, value)
      retained += size
    }
    return value
  }
}

/** Prepare priorities once, keeping all range statistics local to this paint. */
export function createConditionalFormatStyleResolver(
  rules: readonly SheetConditionalFormatRule[], read: () => Iterable<ConditionalFormatScopeCell>,
  preparedScopes?: ConditionalFormatScopeReader,
): (row: number, column: number, value: unknown,
  expressionMatches?: (formula: string, rule: SheetConditionalFormatRule) => boolean,
  formulaValue?: (formula: string, rule: SheetConditionalFormatRule) => unknown) => ConditionalFormatVisualStyle {
  const ordered = [...rules].sort((a, b) => a.priority - b.priority)
  const scopes = preparedScopes ?? createConditionalFormatScopeReader(read)
  return (row, column, value, expressionMatches, formulaValue) =>
    conditionalFormatStyleInOrder(ordered, row, column, value, [], scopes, expressionMatches, formulaValue)
}

export function conditionalFormatStyleAt(
  rules: readonly SheetConditionalFormatRule[],
  row: number,
  column: number,
  value: unknown,
  values: readonly number[] = [],
  scopeValues: readonly ConditionalFormatScopeCell[] | ConditionalFormatScopeReader = [],
  expressionMatches?: (formula: string, rule: SheetConditionalFormatRule) => boolean,
  formulaValue?: (formula: string, rule: SheetConditionalFormatRule) => unknown,
): ConditionalFormatVisualStyle {
  return conditionalFormatStyleInOrder([...rules].sort((a, b) => a.priority - b.priority),
    row, column, value, values, scopeValues, expressionMatches, formulaValue)
}

function conditionalFormatStyleInOrder(
  rules: readonly SheetConditionalFormatRule[], row: number, column: number, value: unknown,
  values: readonly number[], scopeValues: readonly ConditionalFormatScopeCell[] | ConditionalFormatScopeReader,
  expressionMatches?: (formula: string, rule: SheetConditionalFormatRule) => boolean,
  formulaValue?: (formula: string, rule: SheetConditionalFormatRule) => unknown,
): ConditionalFormatVisualStyle {
  const output: ConditionalFormatVisualStyle = {}
  const assigned = new Set<keyof SheetConditionalFormatStyle>()
  for (const rule of rules) {
    if (rule.type === 'office') continue
    if (!rule.ranges.some(range => contains(range, row, column))) continue
    const needsScope = conditionalFormatReadsScope(rule)
    const scope = needsScope ? typeof scopeValues === 'function' ? scopeValues(rule) : valuesInRule(rule, scopeValues) : undefined
    // A prepared reader owns readiness. Missing data must not fabricate min/max
    // from the painted cell while its range is still being computed.
    if (needsScope && typeof scopeValues === 'function' && !scope) continue
    const numericValues = scope?.numeric ?? values
    const threshold = (config: { type: string; value?: number | string } | undefined, allowAutomatic = false) => resolveThreshold(config, numericValues, typeof value === 'number' ? value : 0, formula => formulaValue?.(formula, rule), allowAutomatic, scope)
    if (rule.type === 'duplicateValues' || rule.subType === 'duplicateValues') {
      const key = conditionalFormatValueKey(value)
      if (key === undefined) continue
      const count = scope ? scopeValueCounts(scope).get(key) ?? 0 : 0
      if (count < 2) continue
      applyConditionalStyle(output, assigned, rule.style)
      if (rule.stopIfTrue) break
      continue
    }
    if (rule.type === 'uniqueValues' || rule.subType === 'uniqueValues') {
      const key = conditionalFormatValueKey(value)
      if (key === undefined) continue
      const count = scope ? scopeValueCounts(scope).get(key) ?? 0 : 0
      if (count !== 1) continue
      applyConditionalStyle(output, assigned, rule.style)
      if (rule.stopIfTrue) break
      continue
    }
    if (rule.type === 'dataBar' && typeof value === 'number' && Number.isFinite(value)) {
      if (output.dataBar) continue
      const min = threshold(rule.config?.min ?? { type: 'min' }, true)
      const max = threshold(rule.config?.max ?? { type: 'max' }, true)
      if (!Number.isFinite(min) || !Number.isFinite(max) || max <= min || value < min) continue
      const start = min < 0 ? max <= 0 ? 1 : -min / (max - min) : 0
      const negative = value < 0
      const fraction = negative ? max <= 0 ? Math.min(1, (max - value) / (max - min)) : Math.min(1, value / min) * start
        : min < 0 ? Math.min(1, value / max) * (1 - start) : Math.min(1, (value - min) / (max - min))
      output.dataBar = { fraction: Math.max(0, fraction), start, color: negative ? rule.config?.nativeColor ?? '#f8696b' : rule.config?.positiveColor ?? '#638ec6', showValue: rule.config?.isShowValue !== false, gradient: rule.config?.isGradient ?? false, negative }
      continue
    }
    if (rule.type === 'colorScale' && typeof value === 'number' && rule.config?.thresholds?.length) {
      if (!assigned.has('fill')) {
        const color = colorScaleColor(value, numericValues, rule.config.thresholds, formula => formulaValue?.(formula, rule), scope)
        if (color) { output.fill = color; assigned.add('fill') }
      }
      continue
    }
    if (rule.type === 'iconSet' && typeof value === 'number' && Number.isFinite(value) && rule.config?.icons?.length) {
      if (output.icon) continue
      const icons = conditionalIconSequence(rule.config)
      const boundaries = icons.slice(0, -1).map(icon => ({ icon, value: threshold(icon.value) }))
      if (boundaries.some(boundary => !Number.isFinite(boundary.value))) continue
      const selected = boundaries.find(boundary => compareThreshold(boundary.icon.operator, boundary.value, value))?.icon ?? icons.at(-1)
      if (selected?.iconId !== undefined && selected.iconType) {
        output.icon = { iconType: selected.iconType, iconId: selected.iconId, showValue: rule.config.isShowValue !== false }
      }
      continue
    }
    const matches = scope && (rule.type === 'top10' || rule.subType === 'rank' || rule.type === 'average' || rule.subType === 'average')
      ? matchesScopeStatistic(rule, value, scope)
      : evaluateConditionalFormatRule(rule, value, scope?.scoped, formula => expressionMatches?.(formula, rule) ?? false, formula => formulaValue?.(formula, rule))
    if (!matches) continue
    applyConditionalStyle(output, assigned, rule.style)
    if (rule.stopIfTrue) break
  }
  return output
}

// ONLYOFFICE SDK 9.4.0 (onlyoffice-web-comp 99dbe255), cell/sdk-all.js:9033-9037,
// prepares rank/average/duplicate summaries before the per-cell style closure.
// Keep that lifetime here, using this project's value and priority semantics.
function scopeValueCounts(scope: ConditionalFormatScopeValues): ReadonlyMap<string, number> {
  if (scope.counts) return scope.counts
  const counts = new Map<string, number>()
  for (const value of scope.scoped) {
    const key = conditionalFormatValueKey(value)
    if (key !== undefined) counts.set(key, (counts.get(key) ?? 0) + 1)
  }
  return scope.counts = counts
}

function sortedScope(scope: ConditionalFormatScopeValues): readonly number[] {
  return scope.sorted ??= [...scope.numeric].sort((a, b) => a - b)
}

export function conditionalFormatRankCount(rule: SheetConditionalFormatRule, length: number): number {
  const rank = Number(rule.value) || 10
  // ONLYOFFICE aij uses floor for percentage ranks, with at least one result.
  return Math.max(1, rule.isPercent ? Math.floor(length * rank / 100) : Math.ceil(rank))
}

function matchesScopeStatistic(rule: SheetConditionalFormatRule, value: unknown, scope: ConditionalFormatScopeValues): boolean {
  if (typeof value !== 'number' || !Number.isFinite(value) || !(scope.numericCount ?? scope.numeric.length)) return false
  if (rule.type === 'top10' || rule.subType === 'rank') {
    const sorted = scope.rankBoundary === undefined ? sortedScope(scope) : []
    const count = Math.min(sorted.length, conditionalFormatRankCount(rule, sorted.length))
    const boundary = scope.rankBoundary ?? sorted[rule.isBottom ? count - 1 : sorted.length - count]!
    return rule.isBottom ? value <= boundary : value >= boundary
  }
  const average = scope.average ??= scope.numeric.reduce((sum, item) => sum + item, 0) / scope.numeric.length
  return Number.isFinite(average) && compareThreshold(rule.operator === 'lessThan' ? 'lessThan'
    : ['lessThanOrEqual', 'greaterThanOrEqual', 'equal', 'notEqual'].includes(rule.operator) ? rule.operator : 'greaterThan', average, value)
}

function applyConditionalStyle(output: SheetConditionalFormatStyle, assigned: Set<keyof SheetConditionalFormatStyle>, style: SheetConditionalFormatStyle): void {
  for (const key of ['fill', 'fontColor', 'bold', 'italic', 'underline', 'strike'] as const) {
    if (style[key] === undefined || assigned.has(key)) continue
    Object.assign(output, { [key]: style[key] })
    assigned.add(key)
  }
}

export function conditionalFormatValueKey(value: unknown): string | undefined {
  if (value === null || value === undefined || value === '') return undefined
  return `${typeof value}:${String(value).toLocaleLowerCase()}`
}

function compareThreshold(operator: string | undefined, threshold: number, value: number): boolean {
  switch (operator) {
    case 'greaterThan': return value > threshold
    case 'greaterThanOrEqual': return value >= threshold
    case 'lessThan': return value < threshold
    case 'lessThanOrEqual': return value <= threshold
    case 'equal': return value === threshold
    case 'notEqual': return value !== threshold
    default: return value >= threshold
  }
}

function extreme(values: readonly number[], fallback: number, select: typeof Math.min | typeof Math.max): number {
  return values.reduce((current, value) => select(current, value), fallback)
}

function resolveThreshold(config: { type: string; value?: number | string } | undefined, values: readonly number[], fallback: number, formulaValue?: (formula: string) => unknown, allowAutomatic = false, scope?: ConditionalFormatScopeValues): number {
  // Explicit/formula thresholds do not require scanning the source range.
  if (config?.type === 'num' || config?.type === 'formula') {
    const result = config.type === 'formula' ? formulaValue?.(String(config.value ?? '')) : config.value
    const number = typeof result === 'number' || typeof result === 'string' && result.trim() ? Number(result) : Number.NaN
    return Number.isFinite(number) ? number : Number.NaN
  }
  const minimum = (scope?.numericCount ?? values.length) ? scope ? scope.minimum ??= extreme(values, Number.POSITIVE_INFINITY, Math.min) : extreme(values, Number.POSITIVE_INFINITY, Math.min) : fallback
  const maximum = (scope?.numericCount ?? values.length) ? scope ? scope.maximum ??= extreme(values, Number.NEGATIVE_INFINITY, Math.max) : extreme(values, Number.NEGATIVE_INFINITY, Math.max) : fallback
  if (!config || config.type === 'min') return minimum
  if (config.type === 'max') return maximum
  // MS-XLSX ST_CfvoType includes zero only for the automatic data-bar boundaries.
  if (config.type === 'autoMin') return allowAutomatic ? Math.min(0, minimum) : Number.NaN
  if (config.type === 'autoMax') return allowAutomatic ? Math.max(0, maximum) : Number.NaN
  const amount = Number(config.value)
  if (config.type === 'percent' && Number.isFinite(amount)) return minimum + (maximum - minimum) * amount / 100
  if (config.type === 'percentile' && Number.isFinite(amount)) {
    if (scope?.percentiles?.has(amount)) return scope.percentiles.get(amount)!
    const sorted = scope ? sortedScope(scope) : [...values].sort((a, b) => a - b)
    if (!sorted.length) return fallback
    const position = (sorted.length - 1) * Math.max(0, Math.min(100, amount)) / 100
    const lower = Math.floor(position), fraction = position - lower
    return sorted[lower]! + ((sorted[lower + 1] ?? sorted[lower]!) - sorted[lower]!) * fraction
  }
  return fallback
}

function colorScaleColor(value: number, values: readonly number[], thresholds: Array<{ value: { type: string; value?: number | string }; color: string }>, formulaValue?: (formula: string) => unknown, scope?: ConditionalFormatScopeValues): string | undefined {
  const sorted = thresholds.map(item => ({ color: item.color, value: resolveThreshold(item.value, values, value, formulaValue, false, scope) }))
  if (sorted.some(item => !Number.isFinite(item.value))) return undefined
  sorted.sort((a, b) => a.value - b.value)
  if (value <= sorted[0]!.value) return sorted[0]!.color
  for (let index = 1; index < sorted.length; index++) {
    const lower = sorted[index - 1]!, upper = sorted[index]!
    const low = lower.value, high = upper.value
    if (value <= high) return interpolateColor(lower.color, upper.color, high === low ? 1 : (value - low) / (high - low))
  }
  return sorted.at(-1)!.color
}

function interpolateColor(first: string, second: string, fraction: number): string {
  const a = first.match(/[\da-f]{2}/gi), b = second.match(/[\da-f]{2}/gi)
  if (a?.length !== 3 || b?.length !== 3) return first
  return `#${a.map((part, index) => Math.round(parseInt(part, 16) + (parseInt(b[index]!, 16) - parseInt(part, 16)) * fraction).toString(16).padStart(2, '0')).join('')}`
}

function evaluateTimePeriod(operator: string, value: unknown): boolean {
  if (typeof value !== 'number' || !Number.isFinite(value)) return false
  const date = new Date(Date.UTC(1899, 11, 30) + value * 86_400_000), now = new Date()
  const today = Date.UTC(now.getUTCFullYear(), now.getUTCMonth(), now.getUTCDate())
  const serial = (candidate: Date) => Math.floor((Date.UTC(candidate.getUTCFullYear(), candidate.getUTCMonth(), candidate.getUTCDate()) - Date.UTC(1899, 11, 30)) / 86_400_000)
  const current = serial(date), todaySerial = Math.floor((today - Date.UTC(1899, 11, 30)) / 86_400_000)
  if (operator === 'today') return current === todaySerial
  if (operator === 'yesterday') return current === todaySerial - 1
  if (operator === 'tomorrow') return current === todaySerial + 1
  if (operator === 'last7Days') return current >= todaySerial - 6 && current <= todaySerial
  const todayDay = now.getUTCDay()
  if (operator === 'thisWeek') return current >= todaySerial - todayDay && current <= todaySerial + (6 - todayDay)
  if (operator === 'lastWeek') return current >= todaySerial - todayDay - 7 && current < todaySerial - todayDay
  if (operator === 'nextWeek') return current > todaySerial + (6 - todayDay) && current <= todaySerial + (13 - todayDay)
  if (operator === 'thisMonth') return date.getUTCFullYear() === now.getUTCFullYear() && date.getUTCMonth() === now.getUTCMonth()
  if (operator === 'lastMonth') {
    const priorMonth = new Date(Date.UTC(now.getUTCFullYear(), now.getUTCMonth() - 1, 1))
    return date.getUTCFullYear() === priorMonth.getUTCFullYear() && date.getUTCMonth() === priorMonth.getUTCMonth()
  }
  if (operator === 'nextMonth') {
    const nextMonth = new Date(Date.UTC(now.getUTCFullYear(), now.getUTCMonth() + 1, 1))
    return date.getUTCFullYear() === nextMonth.getUTCFullYear() && date.getUTCMonth() === nextMonth.getUTCMonth()
  }
  return false
}

export function validateConditionalFormatDraft(draft: ConditionalFormatDraft): void {
  validateDraft(draft)
}

function validateDraft(draft: ConditionalFormatDraft): void {
  if (!draft.ranges.length || draft.ranges.some(range => !validRange(range))) {
    throw new RangeError('Conditional format requires valid cell ranges')
  }
  if (!['equal', 'notEqual', 'greaterThan', 'greaterThanOrEqual', 'lessThan', 'lessThanOrEqual', 'between', 'notBetween'].includes(draft.operator)) {
    throw new TypeError('Unsupported conditional format operator')
  }
  if (draft.formulaAnchor && (!Number.isSafeInteger(draft.formulaAnchor.row) || !Number.isSafeInteger(draft.formulaAnchor.col)
    || draft.formulaAnchor.row < 0 || draft.formulaAnchor.row > 1_048_575 || draft.formulaAnchor.col < 0 || draft.formulaAnchor.col > 16_383)) throw new RangeError('Conditional format formula origin is out of range')
  if (!isFormulaOperand(draft.formula1)) throw new TypeError('Conditional format value requires a finite number or valid formula')
  if ((draft.operator === 'between' || draft.operator === 'notBetween') && (draft.formula2 === undefined || !isFormulaOperand(draft.formula2))) {
    throw new TypeError('Between conditions require a second number or formula')
  }
  for (const color of [draft.style.fill, draft.style.fontColor]) {
    if (color !== undefined && !/^#[0-9a-f]{6}$/i.test(color)) throw new TypeError('Conditional format colors must use #RRGGBB')
  }
  if (draft.style.bold !== undefined && typeof draft.style.bold !== 'boolean') throw new TypeError('Conditional bold style must be boolean')
  if (!draft.style.fill && !draft.style.fontColor && [draft.style.bold, draft.style.italic, draft.style.underline, draft.style.strike].every(value => value === undefined)) throw new TypeError('Conditional format requires at least one style')
}

function validRange(range: CellRange): boolean {
  return Number.isInteger(range.startRow) && Number.isInteger(range.startCol) && Number.isInteger(range.endRow) && Number.isInteger(range.endCol) &&
    range.startRow >= 0 && range.startCol >= 0 && range.endRow >= range.startRow && range.endCol >= range.startCol && range.endRow <= 1_048_575 && range.endCol <= 16_383
}

function isFormulaOperand(value: string): boolean {
  if (typeof value !== 'string') return false
  const normalized = value.trim().replace(/^=/, '')
  if (!normalized || /^[+-]?(?:Infinity|NaN)$/i.test(value.trim())) return false
  try {
    parseFormula(normalized)
    return readFormulaLexicalTokens(normalized).every(token => token.kind !== 'number' || Number.isFinite(Number(token.text)))
  } catch { return false }
}

function normalizeNumberFormula(value: string): string {
  return value.trim().replace(/^=/, '')
}

function contains(range: CellRange, row: number, column: number): boolean {
  return row >= range.startRow && row <= range.endRow && column >= range.startCol && column <= range.endCol
}

function withPriorities(rules: SheetConditionalFormatRule[]): SheetConditionalFormatRule[] {
  return rules.map((rule, index) => ({ ...rule, priority: index + 1 }))
}

function cloneRule(rule: SheetConditionalFormatRule): SheetConditionalFormatRule {
  return cloneModel(rule)
}
