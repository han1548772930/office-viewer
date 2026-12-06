import type { MailMergeQueryBuffers, MailMergeQueryInstruction, MailMergeQueryOperand } from '../../../compute/mail-merge-query-protocol'
import type { DocumentMailMergeValue } from './document-mail-merge-data'
import type { DocumentMailMergeQuery } from './document-mail-merge-query'
import { WasmProtocolError } from '../../../platform/wasm/task-protocol'

/** Locale collation, String/Number coercion and casing belong to the browser.
 * This adapter does not filter or reorder recipient rows. Rust consumes the
 * prepared ranks, folded scalar dictionary and finite numeric values. */
export async function prepareMailMergeQueryPlatform(values: DocumentMailMergeValue[], fields: string[], rowCount: number,
  query: DocumentMailMergeQuery, sourceBytes: number, maximum: number, yieldAndCheck: () => Promise<void>): Promise<MailMergeQueryBuffers> {
  const columns = new Map(fields.map((field, index) => [field.toLocaleLowerCase('en-US'), index]))
  const column = (name: string) => {
    const index = columns.get(name.toLocaleLowerCase('en-US'))
    if (index === undefined) throw new WasmProtocolError('MAIL_MERGE_QUERY_COLUMN_MISSING', `邮件合并查询列不存在：${name}`)
    return index
  }
  const sourceCount = values.length, program: MailMergeQueryInstruction[] = []
  let operandCount = 0
  const bind = (operand: { column: string } | { value: DocumentMailMergeValue }): MailMergeQueryOperand => {
    operandCount++
    if ('column' in operand) return { kind: 'column', index: column(operand.column) }
    if (sourceBytes + values.length * 64 + operandCount * 32 + 8 * 1024 * 1024 > maximum) throw new RangeError('邮件合并查询常量超过工作内存预算。')
    values.push(operand.value)
    return { kind: 'constant', index: values.length - sourceCount - 1 }
  }
  const compile = (predicate: NonNullable<DocumentMailMergeQuery['where']>): void => {
    if (predicate.kind === 'and' || predicate.kind === 'or') {
      compile(predicate.left); compile(predicate.right); program.push({ kind: predicate.kind })
    } else if (predicate.kind === 'not') { compile(predicate.child); program.push({ kind: 'not' }) }
    else if (predicate.kind === 'null') program.push({ kind: 'null', left: bind(predicate.left), negate: predicate.negate })
    else if (predicate.kind === 'in') program.push({ kind: 'in', left: bind(predicate.left), values: predicate.values.map(bind), negate: predicate.negate })
    else program.push({ kind: 'compare', left: bind(predicate.left), right: bind(predicate.right), operator: predicate.operator })
  }
  if (query.where) compile(query.where)
  const order = query.order.map(item => ({ column: column(item.column), descending: item.descending }))
  const dictionary: string[] = [], folded: string[] = [], lookup = new Map<string, number>()
  let dictionaryUnits = 0, characterCount = 0
  const admit = () => {
    // Original typed input + decoded scalars/dictionaries + independent JS and
    // retained WASM arrays + output/sort scratch. Object overhead is an estimate,
    // never a claim to bound the browser's whole GC heap or WASM page capacity.
    const input = values.length * 13 + (dictionary.length * 2 + 1) * 4 + characterCount * 4
    const control = program.length * 256 + operandCount * 32 + order.length * 32
    const working = sourceBytes + values.length * 32 + dictionaryUnits * 8 + dictionary.length * 112
      + input * 2 + rowCount * 12 + control + 8 * 1024 * 1024
    if (working > maximum || dictionary.length > 2_400_000 || characterCount > 8_000_000) throw new RangeError('邮件合并查询超过工作内存预算。')
  }
  admit()
  const numbers = new Float64Array(values.length), states = new Uint8Array(values.length), textIds = new Uint32Array(values.length)
  for (let at = 0; at < values.length; at++) {
    const value = values[at]!
    if (value !== null) {
      const text = String(value), number = Number(value), numeric = !!text.trim() && Number.isFinite(number)
      states[at] = typeof value === 'number' ? 1 : typeof value === 'boolean' ? 4 : numeric ? 3 : 2
      numbers[at] = numeric ? number : 0
      let id = lookup.get(text)
      if (id === undefined) {
        id = dictionary.length
        const lower = text.toLocaleLowerCase('en-US')
        dictionary.push(text); folded.push(lower); lookup.set(text, id)
        dictionaryUnits += text.length + lower.length
        let visited = 0
        for (const _character of lower) {
          characterCount++
          if (++visited % 16_384 === 0) { admit(); await yieldAndCheck() }
        }
        admit()
      }
      textIds[at] = id
    }
    if (at % 4096 === 4095) await yieldAndCheck()
  }
  admit()
  const offsets = new Uint32Array(dictionary.length + 1), characters = new Uint32Array(characterCount), ranks = new Uint32Array(dictionary.length)
  let out = 0
  for (let index = 0; index < folded.length; index++) {
    offsets[index] = out
    for (const character of folded[index]!) {
      characters[out++] = character.codePointAt(0)!
      if (out % 16_384 === 0) await yieldAndCheck()
    }
    if (index % 4096 === 4095) await yieldAndCheck()
  }
  offsets[dictionary.length] = out
  const collator = new Intl.Collator('en-US', { sensitivity: 'accent' })
  let sorted = new Uint32Array(dictionary.length), scratch = new Uint32Array(dictionary.length), writes = 0
  for (let index = 0; index < sorted.length; index++) sorted[index] = index
  for (let width = 1; width < sorted.length; width *= 2) {
    for (let start = 0; start < sorted.length; start += width * 2) {
      const middle = Math.min(start + width, sorted.length), end = Math.min(start + width * 2, sorted.length)
      let left = start, right = middle
      for (let index = start; index < end; index++) {
        scratch[index] = right >= end || left < middle && collator.compare(dictionary[sorted[left]!]!, dictionary[sorted[right]!]!) <= 0 ? sorted[left++]! : sorted[right++]!
        if (++writes % 16_384 === 0) await yieldAndCheck()
      }
    }
    const previous = sorted; sorted = scratch; scratch = previous
  }
  let rank = 0
  for (let index = 0; index < sorted.length; index++) {
    if (index && collator.compare(dictionary[sorted[index - 1]!]!, dictionary[sorted[index]!]!) !== 0) rank++
    ranks[sorted[index]!] = rank
    if (index % 4096 === 4095) await yieldAndCheck()
  }
  await yieldAndCheck()
  return { numbers, states, textIds, offsets, characters, ranks,
    params: { rowCount, columnCount: fields.length, constantCount: values.length - sourceCount,
      dictionaryCount: dictionary.length, characterCount, program, order } }
}
