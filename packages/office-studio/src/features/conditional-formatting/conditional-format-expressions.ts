import type { CellRange, SheetConditionalFormatRule, WorkbookModel } from '../../domain/model.ts'
import type { FormulaValue } from '../formula/formula-types.ts'
import { FormulaExpressionSource, type FormulaExpressionSourceOptions, type PreparedFormulaExpression } from '../../compute/formula-expression-source.ts'
import { ComputeError } from '../../compute/errors.ts'
import { yieldFormulaHost } from '../../compute/formula-workbook-codec.ts'
import { conditionalFormatFormulaAt } from './conditional-format-formulas.ts'

export type ConditionalFormatFormulaReader = (formula: string, rule: SheetConditionalFormatRule, row: number, column: number) => unknown
export interface ConditionalExpressionArea { rows: readonly number[]; columns: readonly number[] }
export interface ConditionalExpressionOptions extends FormulaExpressionSourceOptions {
  canViewCell(row: number, column: number): boolean
  retainedBytes?: number
  sourceFactory?(workbook: WorkbookModel, options: FormulaExpressionSourceOptions): Pick<FormulaExpressionSource, 'evaluate' | 'dispose'>
}
const literal = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?$/
export function conditionalRuleExpressions(rule: SheetConditionalFormatRule): string[] {
  if (rule.type === 'office') return []
  const expressions = new Set<string>()
  const add = (value: string | undefined) => {
    if (value?.trim() && !literal.test(value.trim().replace(/^=/, ''))) expressions.add(value)
  }
  if (rule.type === 'expression' || rule.subType === 'formula') add(rule.formula1 || String(rule.value ?? ''))
  else if (rule.type === 'cellIs' || rule.type === 'highlightCell' && (rule.subType === undefined || rule.subType === 'number')) {
    add(rule.formula1); add(rule.formula2)
  }
  for (const value of [rule.config?.min, rule.config?.max, ...rule.config?.thresholds?.map(item => item.value) ?? [], ...rule.config?.icons?.map(item => item.value) ?? []]) {
    if (value?.type === 'formula') add(String(value.value ?? ''))
  }
  return [...expressions]
}
interface Entry { value: FormulaValue | undefined; bytes: number }
interface Request { key: string; expression: PreparedFormulaExpression; bytes: number }
const inside = (range: CellRange, row: number, column: number) => row >= range.startRow && row <= range.endRow && column >= range.startCol && column <= range.endCol

/** ONLYOFFICE aij/Bb caches a rule's per-cell result in its worksheet context
 * (cell/sdk-all.js:9031-9037, 99dbe255). This cache belongs to a whole workbook
 * revision, covering dynamic references too; it never guesses static deps.
 * Preparation traverses only requested visible/printed cells, in bounded jobs.
 * No formula evaluation, source conversion or transfer occurs while painting. */
export class ConditionalFormatExpressions {
  private readonly rules: Array<{ rule: SheetConditionalFormatRule; index: number; formulas: string[] }>
  private readonly ruleIndices = new Map<SheetConditionalFormatRule, number>()
  private readonly cache = new Map<string, Entry>()
  private readonly source: Pick<FormulaExpressionSource, 'evaluate' | 'dispose'>
  private readonly sheetIndex: number
  private readonly options: ConditionalExpressionOptions
  private bytes = 0
  private readonly maximum: number
  private disposed = false
  private queue = Promise.resolve()
  constructor(workbook: WorkbookModel, sheetId: string, rules: readonly SheetConditionalFormatRule[], options: ConditionalExpressionOptions) {
    this.options = options; this.sheetIndex = workbook.sheets.findIndex(sheet => sheet.id === sheetId)
    if (this.sheetIndex < 0) throw new ComputeError('COMPUTE_INVALID_INPUT', '条件格式工作表不存在。')
    this.maximum = options.retainedBytes ?? 16 * 1024 * 1024
    if (!Number.isSafeInteger(this.maximum) || this.maximum <= 0) throw new ComputeError('COMPUTE_INVALID_INPUT', '条件格式缓存预算无效。')
    this.rules = rules.map((rule, index) => ({ rule, index, formulas: conditionalRuleExpressions(rule) })).filter(item => item.formulas.length)
    for (const { rule, index } of this.rules) this.ruleIndices.set(rule, index)
    const sourceOptions = { ...options,
      // Result snapshots and pending request keys coexist with the retained cache.
      memoryBudgetBytes: (options.memoryBudgetBytes ?? 256 * 1024 * 1024) - this.maximum * 3 }
    this.source = options.sourceFactory?.(workbook, sourceOptions) ?? new FormulaExpressionSource(workbook, sourceOptions)
  }
  get retainedBytes(): number { return this.bytes }
  snapshot(areas: readonly ConditionalExpressionArea[]): ConditionalFormatFormulaReader {
    this.assertReady(areas)
    const values = new Map<string, FormulaValue | undefined>()
    for (const item of this.requests(areas)) if (item) values.set(item.key, this.cache.get(item.key)?.value)
    const indices = new Map(this.ruleIndices)
    return (formula, rule, row, column) => {
      const number = formula.trim().replace(/^=/, '')
      if (literal.test(number)) return Number(number)
      const index = indices.get(rule)
      return index === undefined ? undefined : values.get(`${index}/${row}/${column}/${formula}`)
    }
  }
  private check() {
    if (this.disposed || this.options.signal.aborted) throw new ComputeError('COMPUTE_CANCELLED', '条件格式公式准备已取消。')
    this.options.assertCurrent(); this.options.customFunctions?.assertCurrent()
  }
  private key(formula: string, index: number, row: number, column: number): string { return `${index}/${row}/${column}/${formula}` }
  readonly read: ConditionalFormatFormulaReader = (formula, rule, row, column) => {
    if (this.disposed || this.options.signal.aborted) return undefined
    const number = formula.trim().replace(/^=/, '')
    if (literal.test(number)) return Number(number)
    const index = this.ruleIndices.get(rule)
    return index === undefined ? undefined : this.cache.get(this.key(formula, index, row, column))?.value
  }
  dispose(): void { if (this.disposed) return; this.disposed = true; this.source.dispose(); this.cache.clear(); this.bytes = 0 }
  private *requests(areas: readonly ConditionalExpressionArea[]): Generator<Request | undefined> {
    if (!this.rules.length) return
    for (const area of areas) for (const row of area.rows) for (const column of area.columns) {
      yield undefined // Count empty/denied/nonmatching cells at the host yield boundary too.
      if (!this.options.canViewCell(row, column)) continue
      for (const { rule, index, formulas } of this.rules) {
        if (!rule.ranges.some(range => inside(range, row, column))) continue
        for (const formula of formulas) {
          const key = this.key(formula, index, row, column)
          const translated = conditionalFormatFormulaAt(formula, rule, row, column)
          if (translated !== undefined) yield { key, bytes: key.length * 2 + 96,
            expression: { sheetIndex: this.sheetIndex, row, column, formula: translated.startsWith('=') ? translated : `=${translated}` } }
        }
      }
    }
  }
  assertReady(areas: readonly ConditionalExpressionArea[]): void {
    this.check()
    for (const request of this.requests(areas)) if (request && !this.cache.has(request.key)) throw new ComputeError('COMPUTE_NOT_READY', '条件格式公式尚未准备完成。')
  }
  prepare(areas: readonly ConditionalExpressionArea[]): Promise<void> {
    const run = this.queue.then(() => this.prepareAreas(areas))
    this.queue = run.catch(() => {})
    return run
  }
  private async prepareAreas(areas: readonly ConditionalExpressionArea[]): Promise<void> {
    this.check()
    if (!this.rules.length) return
    const pinned = new Set<string>(); let requestedBytes = 0, work = 0, batch: Request[] = []
    let batchBytes = 0
    const flush = async () => {
      if (!batch.length) return
      const values = await this.source.evaluate(batch.map(item => item.expression)); this.check()
      if (values.length !== batch.length) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '条件格式公式结果数量不匹配。')
      for (let index = 0; index < batch.length; index++) {
        const item = batch[index]!, value = values[index], bytes = item.bytes + (typeof value === 'string' ? value.length * 2 : 32)
        if (bytes > this.maximum) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '条件格式单个结果超过缓存预算。')
        for (const [key, entry] of this.cache) {
          if (this.bytes + bytes <= this.maximum) break
          if (!pinned.has(key)) { this.cache.delete(key); this.bytes -= entry.bytes }
        }
        if (this.bytes + bytes > this.maximum) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '条件格式请求区域超过缓存预算。')
        this.cache.set(item.key, { value, bytes }); this.bytes += bytes
      }
      batch = []; batchBytes = 0; await yieldFormulaHost(); this.check()
    }
    for (const item of this.requests(areas)) {
      if (++work % 512 === 0) { await yieldFormulaHost(); this.check() }
      if (!item) continue
      if (pinned.has(item.key)) continue
      pinned.add(item.key); requestedBytes += item.bytes + 32
      if (requestedBytes > this.maximum) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '条件格式请求区域超过缓存预算。')
      const cached = this.cache.get(item.key)
      if (cached) { this.cache.delete(item.key); this.cache.set(item.key, cached); continue }
      batchBytes += item.expression.formula.length * 2 + item.bytes
      if (batchBytes > this.maximum) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '条件格式表达式准备超过预算。')
      batch.push(item)
      if (batch.length === 512) await flush()
    }
    await flush(); this.check()
    // Eviction must not have removed an earlier cell of this same request.
    for (const key of pinned) if (!this.cache.has(key)) throw new ComputeError('COMPUTE_NOT_READY', '条件格式缓存已失效。')
  }
}
