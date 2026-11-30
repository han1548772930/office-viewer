import { formulaArray } from './formula-array-runtime.ts'
import { failFormula } from './formula-function-context.ts'
import { isSafeRegExp, isValidRegExp } from './formula-regexp-check.ts'
import { formulaError, type FormulaArrayResult, type FormulaValue } from './formula-types.ts'

export interface FormulaRegexTask {
  operation: 'test' | 'extract' | 'replace'
  text: string
  pattern: string
  /** Omitted mode preserves the fixed Univer capture-group default. */
  mode?: 0 | 1 | 2
  insensitive?: boolean
  replacement?: string
  occurrence?: number
}
export type FormulaRegexResult = FormulaValue | FormulaArrayResult
export type FormulaRegexExecutor = (task: FormulaRegexTask) => FormulaRegexResult
export class FormulaRegexPending extends Error {
  readonly task: FormulaRegexTask;
  constructor(task: FormulaRegexTask) { super('Formula regular expression is pending');
    this.task = task;
     this.name = 'FormulaRegexPending' }
}
export interface FormulaRegexLimits { maxOutputCodeUnits?: number; maxMatches?: number; checkCancellation?: () => void }
export interface FormulaRegexSession { readonly matched: number; step(matchBudget: number): boolean; finish(): FormulaRegexResult }

function compile(pattern: string, insensitive: boolean): RegExp {
  if (pattern.length > 8192) failFormula('#NUM!')
  let source = pattern, flags = 'gu'
  const slash = /^\/([\s\S]*)\/([dgimsuvy]*)$/.exec(pattern)
  if (slash) { source = slash[1]!; flags += slash[2]! }
  const inline = /^\(\?([ims]+)\)/.exec(source)
  if (inline) { source = source.slice(inline[0].length); flags += inline[1]! }
  if (insensitive) flags += 'i'
  flags = [...new Set(flags)].join('')
  if (flags.includes('v')) flags = flags.replace('u', '')
  try {
    const expression = new RegExp(source, flags)
    if (!isValidRegExp(source) || !isSafeRegExp(expression)) failFormula('#REF!')
    return expression
  } catch { failFormula('#REF!') }
}
function advanceEmpty(text: string, position: number): number {
  const first = text.charCodeAt(position), second = text.charCodeAt(position + 1)
  return position + (first >= 0xd800 && first <= 0xdbff && second >= 0xdc00 && second <= 0xdfff ? 2 : 1)
}

/** JavaScript replacement tokens remain compatible with the fixed source,
 * including $&, $$, $1..$99, named captures and prefix/suffix references. The
 * budget is checked before concatenating the output fragments. */
function replacementText(replacement: string, match: RegExpExecArray, text: string, maximum: number): string {
  const pieces: string[] = []
  let size = 0, start = 0
  const append = (part: string) => { size += part.length; if (size > maximum) failFormula('#NUM!'); pieces.push(part) }
  for (let index = 0; index < replacement.length; index++) {
    if (replacement[index] !== '$' || index + 1 >= replacement.length) continue
    let value: string | undefined, consumed = 1
    const next = replacement[index + 1]!
    if (next === '$') value = '$'
    else if (next === '&') value = match[0]
    else if (next === '`') value = text.slice(0, match.index)
    else if (next === "'") value = text.slice(match.index + match[0].length)
    else if (next === '<' && match.groups) {
      const end = replacement.indexOf('>', index + 2)
      if (end >= 0) { value = match.groups[replacement.slice(index + 2, end)] ?? ''; consumed = end - index }
    } else if (/[0-9]/.test(next)) {
      let number = Number(next)
      const second = replacement[index + 2]
      if (second !== undefined && /[0-9]/.test(second) && number * 10 + Number(second) > 0 && number * 10 + Number(second) < match.length) {
        number = number * 10 + Number(second); consumed = 2
      }
      if (number > 0 && number < match.length) value = match[number] ?? ''
    }
    if (value === undefined) continue
    append(replacement.slice(start, index)); append(value)
    index += consumed; start = index + 1
  }
  append(replacement.slice(start))
  return pieces.join('')
}

export function createFormulaRegexSession(task: FormulaRegexTask, limits: FormulaRegexLimits = {}): FormulaRegexSession {
  if (task.text.length > 16 * 1024 * 1024 || (task.replacement?.length ?? 0) > 16 * 1024 * 1024) failFormula('#NUM!')
  const maximum = limits.maxOutputCodeUnits ?? 16 * 1024 * 1024, maxMatches = limits.maxMatches ?? 1_000_000
  if (!Number.isSafeInteger(maximum) || maximum < 0 || !Number.isSafeInteger(maxMatches) || maxMatches < 0) failFormula('#NUM!')
  const expression = compile(task.pattern, task.insensitive === true), occurrence = task.occurrence ?? 0
  if (!Number.isSafeInteger(occurrence) || Math.abs(occurrence) > maxMatches) failFormula('#VALUE!')
  if (task.mode !== undefined && ![0, 1, 2].includes(task.mode)) failFormula('#VALUE!')
  const output: string[] = [], matches: RegExpExecArray[] = []
  let outputLength = 0, retainedLength = 0, count = 0, cursor = 0, done = false, result: FormulaRegexResult = null
  const append = (part: string) => { outputLength += part.length; if (outputLength > maximum) failFormula('#NUM!'); output.push(part) }
  const replace = (match: RegExpExecArray) => {
    append(task.text.slice(cursor, match.index))
    append(replacementText(task.replacement ?? '', match, task.text, maximum - outputLength))
    cursor = match.index + match[0].length
  }
  const complete = () => {
    if (task.operation === 'test') result = count > 0
    else if (task.operation === 'extract') result = count ? formulaArray(output.length, 1, output) : formulaError('#N/A')
    else {
      if (occurrence < 0 && count >= -occurrence) replace(matches[(count + occurrence) % matches.length]!)
      append(task.text.slice(cursor)); result = output.join('')
    }
    done = true
  }
  return {
    get matched() { return count },
    step(matchBudget) {
      if (!Number.isSafeInteger(matchBudget) || matchBudget < 1) throw new Error('Regex step budget must be positive')
      if (done) return true
      for (let work = 0; work < matchBudget; work++) {
        limits.checkCancellation?.()
        const match = expression.exec(task.text)
        if (!match) { complete(); return true }
        if (++count > maxMatches) failFormula('#NUM!')
        if (!match[0].length) expression.lastIndex = advanceEmpty(task.text, expression.lastIndex)
        if (task.operation === 'test') { result = true; done = true; return true }
        if (task.operation === 'extract') {
          if (task.mode === 1) { append(match[0]); continue }
          const values = task.mode === 0 || match.length === 1 ? [match[0]] : match.slice(1).map(value => value ?? '')
          for (const value of values) append(value)
          result = values.length === 1 ? values[0]! : formulaArray(1, values.length, values)
          done = true; return true
        }
        if (occurrence < 0) {
          // A bounded ring retains only the requested distance from the end.
          const index = (count - 1) % -occurrence
          const size = (value: RegExpExecArray | undefined) => value ? value.reduce((total, part) => total + (part?.length ?? 0) + 4, 0) : 0
          retainedLength += size(match) - size(matches[index])
          if (retainedLength > maximum) failFormula('#NUM!')
          matches[index] = match
        } else if (occurrence === 0 || occurrence === count) {
          replace(match)
          if (occurrence > 0) { append(task.text.slice(cursor)); result = output.join(''); done = true; return true }
        }
      }
      return false
    },
    finish() { if (!done) throw new Error('Regex session has not completed'); return result },
  }
}
export function executeFormulaRegex(task: FormulaRegexTask, limits: FormulaRegexLimits = {}): FormulaRegexResult {
  const session = createFormulaRegexSession(task, limits)
  while (!session.step(128)) { /* The small local path uses the same session. */ }
  return session.finish()
}
export function estimateFormulaRegexBytes(task: FormulaRegexTask, result?: FormulaRegexResult): number {
  const input = (task.text.length + task.pattern.length + (task.replacement?.length ?? 0)) * 2
  const output = typeof result === 'string' ? result.length * 2 : result && typeof result === 'object' && result.kind === 'array'
    ? result.values.reduce<number>((sum, value) => sum + (typeof value === 'string' ? value.length * 2 : 8), 0) + result.values.length * 8 : 8
  return input + output
}
