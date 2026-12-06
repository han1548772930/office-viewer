import { isWasmRecord, matchesWasmTaskControl, type WasmTaskControl } from '../../../platform/wasm/task-protocol'

export const DOCUMENT_GRAMMAR_MAX_UNITS = 16_384
export const DOCUMENT_GRAMMAR_LANGUAGES = Object.freeze(['en', 'en-US', 'en-GB', 'en-CA', 'en-AU', 'en-IN'])
export const DOCUMENT_GRAMMAR_BUDGET = Object.freeze({ maxInputBytes: DOCUMENT_GRAMMAR_MAX_UNITS * 2,
  maxOutputBytes: 1024 * 1024, maxWorkingBytes: 256 * 1024 * 1024 })
export interface DocumentGrammarDiagnostic {
  start: number; end: number; ruleId: string; category: string; message: string; replacements: readonly string[]; priority: number
}
export interface DocumentGrammarResult { engine: 'harper-core/3.0.0'; issues: readonly DocumentGrammarDiagnostic[]; truncated: boolean }
export interface DocumentGrammarSnapshot { unitId: string; revision: number }
export interface DocumentGrammarExclusions { rules: readonly string[]; ranges: readonly { start: number; end: number; ruleId: string }[] }
export const EMPTY_DOCUMENT_GRAMMAR_EXCLUSIONS: DocumentGrammarExclusions = Object.freeze({ rules: Object.freeze([]), ranges: Object.freeze([]) })

export function validDocumentGrammarExclusions(value: unknown, length: number): value is DocumentGrammarExclusions {
  if (!isWasmRecord(value) || !Array.isArray(value.rules) || !Array.isArray(value.ranges) || value.rules.length > 2000 || value.ranges.length > 2000) return false
  const rule = (id: unknown) => typeof id === 'string' && !!id && id.length < 256
  return value.rules.every(rule) && value.ranges.every(range => isWasmRecord(range) && rule(range.ruleId)
    && Number.isSafeInteger(range.start) && Number.isSafeInteger(range.end) && (range.start as number) >= 0
    && (range.end as number) >= (range.start as number) && (range.end as number) <= length)
}

export function documentGrammarLanguageAvailable(language: string): boolean { return DOCUMENT_GRAMMAR_LANGUAGES.includes(language) }
export function validDocumentGrammarReplacement(value: unknown): value is string {
  return typeof value === 'string' && value.length <= 4096 && !/[\p{Cc}\p{Cs}\u2028\u2029\uFFFC\uFFFD]/u.test(value)
}
export function validDocumentGrammarResult(value: unknown, length: number): value is DocumentGrammarResult {
  if (!isWasmRecord(value) || value.engine !== 'harper-core/3.0.0' || typeof value.truncated !== 'boolean'
    || !Array.isArray(value.issues) || value.issues.length > 256) return false
  return value.issues.every(issue => isWasmRecord(issue) && Number.isSafeInteger(issue.start) && Number.isSafeInteger(issue.end)
    && (issue.start as number) >= 0 && (issue.end as number) >= (issue.start as number) && (issue.end as number) <= length
    && typeof issue.ruleId === 'string' && !!issue.ruleId && issue.ruleId.length < 256
    && typeof issue.category === 'string' && issue.category.length < 128 && typeof issue.message === 'string' && issue.message.length <= 16_384
    && Number.isInteger(issue.priority) && (issue.priority as number) >= 0 && (issue.priority as number) <= 255
    && Array.isArray(issue.replacements) && issue.replacements.length <= 12 && issue.replacements.every(validDocumentGrammarReplacement))
}
export function readDocumentGrammarReply(value: unknown, context: WasmTaskControl, length: number): DocumentGrammarResult {
  if (!isWasmRecord(value) || !matchesWasmTaskControl(value.context, context) || !validDocumentGrammarResult(value.result, length)) {
    throw new TypeError('语法校对结果或原文范围无效。')
  }
  return value.result
}
