import type { Disposable } from '../../api/events.ts'
import type { WorkbookModel } from '../../domain/model.ts'
import type { FormulaEvaluationOptions, FormulaValue } from './formula-types.ts'
import { formulaError, isFormulaError } from './formula-types.ts'
import { createFormulaRecalculationSession, type FormulaRecalculationSession } from './formula-engine.ts'
import { FormulaCustomPending, type FormulaCustomArgument, type FormulaCustomCall, type FormulaCustomFunctionDescriptor,
  type FormulaCustomLambda, type FormulaCustomResult } from './formula-custom-runtime.ts'
import { FormulaEvaluationAborted } from './formula-numeric-runtime.ts'
import { sheetFormulaHostPolicy } from '../sheet-workbench/sheet-formula-policy.ts'
import { parseDate, parseNumber, parseTime } from '../sheet-workbench/number-format-engine/parse-value.ts'
import { DateSystem } from '../sheet-workbench/number-format-engine/date-system.ts'
import { ComputeError } from '../../compute/errors.ts'
import type { FormulaCustomCallPacket, FormulaCustomResultPacket } from '../../compute/formula-custom-protocol.ts'
import { decodeCustomCall, encodeCustomResult } from '../../compute/formula-custom-codec.ts'
import { yieldFormulaHost } from '../../compute/formula-workbook-codec.ts'

export type FormulaFunctionPrimitive = number | string | boolean | null
export type FormulaFunctionResultValueType = FormulaFunctionPrimitive | FormulaFunctionPrimitive[][]
export type FormulaFunctionValueType = FormulaFunctionPrimitive | FormulaFunctionPrimitive[][] | FormulaCustomLambdaValue
export type IRegisterFunction = (...args: FormulaFunctionValueType[]) => FormulaFunctionResultValueType
export type IRegisterAsyncFunction = (...args: FormulaFunctionValueType[]) => Promise<FormulaFunctionResultValueType>
export interface FormulaCustomFunctionInfo {
  functionName: string; aliasFunctionName?: string; functionType: number; description: string; abstract: string
  functionParameter: Array<{ name: string; detail: string; example: string; require: 0 | 1; repeat: 0 | 1 }>
}
export interface FormulaCustomFunctionRegistrationOptions {
  locales?: Record<string, Record<string, unknown>>
  description?: string | FormulaCustomFunctionInfo
}
export type FormulaCustomFunctionDescription = string | FormulaCustomFunctionRegistrationOptions
export interface FormulaCustomValueObject {
  isLambda(): false; isArray(): boolean; isError(): boolean; isNull(): boolean; isAsyncObject(): false
  getValue(): FormulaFunctionResultValueType
  toValue(): FormulaFunctionPrimitive[][]
  getFirstCell(): FormulaCustomValueObject
  getRowCount(): number; getColumnCount(): number
}
export interface FormulaCustomAsyncObject {
  isAsyncObject(): true
  getValue(): Promise<FormulaCustomValueObject>
}
export interface FormulaCustomLambdaValue {
  isLambda(): true
  getLambdaPrivacyVarKeys(): string[]
  executeCustom(...values: FormulaFunctionPrimitive[]): FormulaCustomValueObject | FormulaCustomAsyncObject
}
interface Entry extends FormulaCustomFunctionDescriptor {
  callback: IRegisterFunction | IRegisterAsyncFunction
  options: FormulaCustomFunctionRegistrationOptions
}
export interface FormulaCustomHostOptions {
  userId?: string; now?: Date; randomSeed?: number; numberFormatLocale?: string; maxCalculatedCells?: number
  maxBytes?: number; checkCurrent?: () => void
  /** Additional actual-read policy for source expressions and callback LAMBDA captures. */
  canReadRange?: FormulaEvaluationOptions['canReadRange']
}
export interface FormulaCustomFunctionHost {
  invoke(packet: FormulaCustomCallPacket, signal?: AbortSignal): Promise<FormulaCustomResultPacket>
}
export interface FormulaCustomFunctionSnapshot {
  generation: number
  descriptors: readonly FormulaCustomFunctionDescriptor[]
  assertCurrent(): void
  onInvalidated(callback: () => void): Disposable
  createHost(workbook: WorkbookModel, options?: FormulaCustomHostOptions): FormulaCustomFunctionHost
}
/** A Studio owns one registry. Registrations retain real JS closures, are
 * versioned, and disposal cannot remove a newer replacement registration. */
export class FormulaCustomFunctionRegistry {
  private readonly entries = new Map<string, Entry>()
  private readonly observers = new Set<() => void>()
  private sequence = 0
  private revision = 0
  private disposed = false
  get generation(): number { return this.revision }
  onChanged(callback: () => void): Disposable { this.observers.add(callback); return { dispose: () => this.observers.delete(callback) } }
  register(name: string, callback: IRegisterFunction, description?: FormulaCustomFunctionDescription): Disposable {
    return this.add(name, callback, false, description)
  }
  registerAsync(name: string, callback: IRegisterAsyncFunction, description?: FormulaCustomFunctionDescription): Disposable {
    return this.add(name, callback, true, description)
  }
  list(): Array<FormulaCustomFunctionDescriptor & FormulaCustomFunctionRegistrationOptions> {
    return [...this.entries.values()].map(entry => ({ id: entry.id, name: entry.name, asynchronous: entry.asynchronous,
      ...structuredClone(entry.options) }))
  }
  capture(): FormulaCustomFunctionSnapshot {
    if (this.disposed) throw new ComputeError('COMPUTE_DISPOSED', '自定义函数注册表已释放')
    const generation = this.revision, entries = new Map(this.entries)
    const descriptors = Object.freeze([...entries.values()].map(entry => Object.freeze({ id: entry.id, name: entry.name, asynchronous: entry.asynchronous })))
    const assertCurrent = () => {
      if (this.disposed) throw new ComputeError('COMPUTE_DISPOSED', '自定义函数注册表已释放')
      if (this.revision !== generation) throw new ComputeError('COMPUTE_STALE_RESULT', '自定义函数注册版本已变更')
    }
    return { generation, descriptors, assertCurrent, onInvalidated: callback => {
      assertCurrent(); return this.onChanged(callback)
    },
      createHost: (workbook, options = {}) => createCustomHost(workbook, entries, descriptors, assertCurrent, options) }
  }
  dispose(): void {
    if (this.disposed) return; this.disposed = true; this.entries.clear(); this.revision++
    try { for (const observer of this.observers) observer() } finally { this.observers.clear() }
  }
  private add(name: string, callback: IRegisterFunction | IRegisterAsyncFunction, asynchronous: boolean, description?: FormulaCustomFunctionDescription): Disposable {
    if (this.disposed) throw new ComputeError('COMPUTE_DISPOSED', '自定义函数注册表已释放')
    if (typeof name !== 'string' || !/^[\p{L}_\\][\p{L}\p{M}\p{N}_.\\]*$/u.test(name) || name.length > 255
      || /^[A-Za-z]{1,3}[1-9]\d*$/.test(name) || typeof callback !== 'function') throw new ComputeError('COMPUTE_INVALID_INPUT', '自定义函数名称或回调无效')
    const normalized = name.toUpperCase(), options: FormulaCustomFunctionRegistrationOptions = typeof description === 'string' ? { description }
      : description ? structuredClone(description) : {}
    const entry: Entry = { id: ++this.sequence, name: normalized, callback, asynchronous, options }
    this.entries.set(normalized, entry); this.changed()
    let released = false
    return { dispose: () => {
      if (released) return; released = true
      if (this.entries.get(normalized) !== entry) return
      this.entries.delete(normalized); this.changed()
    } }
  }
  private changed(): void {
    this.revision++
    for (const observer of this.observers) observer()
  }
}
function publicScalar(value: FormulaValue): FormulaFunctionPrimitive { return isFormulaError(value) ? value.code : value }
function publicResult(value: FormulaCustomResult): FormulaFunctionResultValueType {
  if (value === null || typeof value !== 'object' || value.kind !== 'array') return publicScalar(value)
  return Array.from({ length: value.rows }, (_, row) => value.values.slice(row * value.columns, (row + 1) * value.columns).map(publicScalar))
}
function wrapValue(result: FormulaCustomResult): FormulaCustomValueObject {
  const array = result !== null && typeof result === 'object' && result.kind === 'array' ? result : undefined
  return { isLambda: () => false, isArray: () => Boolean(array), isError: () => isFormulaError(result), isNull: () => result === null,
    isAsyncObject: () => false, getValue: () => publicResult(result),
    toValue: () => array ? publicResult(array) as FormulaFunctionPrimitive[][] : [[publicScalar(result as FormulaValue)]],
    getFirstCell: () => wrapValue(array ? array.values[0]! : result), getRowCount: () => array?.rows ?? 1, getColumnCount: () => array?.columns ?? 1 }
}
function normalizeScalar(value: unknown, workbook: WorkbookModel, now: Date): FormulaValue {
  if (value === null || typeof value === 'boolean') return value
  if (typeof value === 'number') return Number.isFinite(value) ? value : formulaError('#NUM!')
  if (typeof value !== 'string') return formulaError('#VALUE!')
  const text = value.trim(), upper = text.toUpperCase()
  if (/^#(?:DIV\/0!|N\/A|NAME\?|NULL!|NUM!|REF!|VALUE!|CIRCULAR!|SPILL!|CALC!|GETTING_DATA)$/.test(upper)) return formulaError(upper)
  if (upper === 'TRUE' || upper === 'FALSE') return upper === 'TRUE'
  if (text.startsWith('"') && text.endsWith('"') && text.length > 1) return text.slice(1, -1).replaceAll('""', '"')
  const number = Number(text)
  if (text && Number.isFinite(number) && String(number) === text) return number
  const parseOptions = { dateSystem: workbook.date1904 ? DateSystem.Date1904 : DateSystem.Date1900, locale: 'en', currentYear: now.getFullYear() }
  const patterned = /[%$€£¥,():/]/.test(text) || /^\d{4}[-.]/.test(text) ? parseDate(text, parseOptions) ?? parseTime(text, parseOptions) ?? parseNumber(text, parseOptions) : null
  return patterned?.v !== undefined && Number.isFinite(patterned.v) ? patterned.v : value
}
function normalizeResult(value: unknown, workbook: WorkbookModel, now: Date, maxCells: number): FormulaCustomResult {
  if (!Array.isArray(value)) return normalizeScalar(value, workbook, now)
  const rows = value.length, columns = Array.isArray(value[0]) ? value[0].length : 0
  if (!rows || !columns || rows > 1_048_576 || columns > 16_384 || rows * columns > maxCells
    || !value.every(row => Array.isArray(row) && row.length === columns)) return formulaError('#VALUE!')
  const values: FormulaValue[] = []
  for (const row of value) for (const cell of row) values.push(normalizeScalar(cell, workbook, now))
  return { kind: 'array', rows, columns, values }
}
function createCustomHost(workbook: WorkbookModel, entries: ReadonlyMap<string, Entry>, descriptors: readonly FormulaCustomFunctionDescriptor[],
  assertRegistration: () => void, options: FormulaCustomHostOptions): FormulaCustomFunctionHost {
  const maxBytes = options.maxBytes ?? 128 * 1024 * 1024, maxCells = options.maxCalculatedCells ?? 1_000_000, now = options.now ?? new Date()
  let signal: AbortSignal | undefined, session: FormulaRecalculationSession | undefined, lambdaSequence = 0
  const cache = new Map<string, { functionId: number; result: FormulaCustomResult }>()
  const check = () => { assertRegistration(); options.checkCurrent?.(); if (signal?.aborted) throw new ComputeError('COMPUTE_CANCELLED', '自定义函数计算已取消') }
  const lookup = (call: FormulaCustomCall): Entry => {
    check(); const entry = entries.get(call.name)
    if (!entry || entry.id !== call.functionId) throw new ComputeError('COMPUTE_STALE_RESULT', '自定义函数执行器与任务注册版本不一致')
    return entry
  }
  const calculated = (): FormulaRecalculationSession => session ??= createFormulaRecalculationSession(workbook, undefined, {
    ...sheetFormulaHostPolicy(options.userId ?? 'local-user'), now, randomSeed: options.randomSeed, numberFormatLocale: options.numberFormatLocale,
    ...(options.canReadRange ? { canReadRange: (sheet, range) => sheetFormulaHostPolicy(options.userId ?? 'local-user').canReadRange?.(sheet, range) !== false
      && options.canReadRange!(sheet, range) } : {}),
    maxCalculatedCells: maxCells, customFunctions: descriptors, customKernel: call => {
      const entry = lookup(call), cached = cache.get(call.callKey)
      if (cached?.functionId === call.functionId) return cached.result
      if (entry.asynchronous) throw new FormulaCustomPending(call)
      const result = invokeSync(call, entry); cache.set(call.callKey, { functionId: call.functionId, result }); return result
    },
  } satisfies FormulaEvaluationOptions)
  const lambda = (descriptor: FormulaCustomLambda, call: FormulaCustomCall): FormulaCustomLambdaValue => ({
    isLambda: () => true, getLambdaPrivacyVarKeys: () => [...descriptor.parameters],
    executeCustom: (...values) => {
      check(); const key = `${call.callKey}/lambda/${++lambdaSequence}`, args = values.map(value => normalizeScalar(value, workbook, now))
      const run = () => { check(); return calculated().evaluateLambda(descriptor, args, call.sheetId, call.formulaCell, key) }
      try { return wrapValue(run()) }
      catch (error) {
        if (!(error instanceof FormulaCustomPending)) throw error
        const finish = async (): Promise<FormulaCustomValueObject> => {
          let pending = error
          while (true) {
            const result = await invokeAsync(pending.call); check()
            cache.set(pending.call.callKey, { functionId: pending.call.functionId, result })
            try { return wrapValue(run()) } catch (next) { if (!(next instanceof FormulaCustomPending)) throw next; pending = next }
            await yieldFormulaHost(); check()
          }
        }
        const result = finish()
        return { isAsyncObject: () => true, getValue: () => result }
      }
    },
  })
  const argument = (value: FormulaCustomArgument, call: FormulaCustomCall): FormulaFunctionValueType =>
    value !== null && typeof value === 'object' && value.kind === 'customLambda' ? lambda(value, call) : publicResult(value)
  function invokeSync(call: FormulaCustomCall, entry = lookup(call)): FormulaCustomResult {
    check()
    try {
      const returned = entry.callback(...call.arguments.map(value => argument(value, call)))
      if (returned instanceof Promise) { void returned.catch(() => undefined); return formulaError('#VALUE!') }
      check(); return normalizeResult(returned, workbook, now, maxCells)
    } catch (error) {
      if (error instanceof FormulaCustomPending || error instanceof FormulaEvaluationAborted || error instanceof ComputeError) throw error
      return formulaError('#VALUE!')
    }
  }
  async function invokeAsync(call: FormulaCustomCall): Promise<FormulaCustomResult> {
    const entry = lookup(call)
    if (call.state?.length) calculated().seedEvaluationState(call.state)
    if (!entry.asynchronous) return invokeSync(call, entry)
    try {
      const returned = await entry.callback(...call.arguments.map(value => argument(value, call)))
      check(); return normalizeResult(returned, workbook, now, maxCells)
    } catch (error) {
      if (error instanceof FormulaCustomPending || error instanceof FormulaEvaluationAborted || error instanceof ComputeError) throw error
      return formulaError('#VALUE!')
    }
  }
  return { invoke: async (packet, invocationSignal) => {
    signal = invocationSignal; check()
    const call = await decodeCustomCall(packet, maxBytes, check, yieldFormulaHost)
    const result = await invokeAsync(call); check()
    return encodeCustomResult(result, maxBytes, check, yieldFormulaHost)
  } }
}
