import type { DocumentMailMergeData, DocumentMailMergeValue } from './document-mail-merge-data'

type Token = { kind: 'word' | 'name' | 'value' | 'symbol'; text: string; value?: DocumentMailMergeValue }
type Operand = { column: string } | { value: DocumentMailMergeValue }
type Predicate = { kind: 'and'; left: Predicate; right: Predicate } | { kind: 'or'; left: Predicate; right: Predicate } | { kind: 'not'; child: Predicate }
  | { kind: 'null'; left: Operand; negate: boolean }
  | { kind: 'compare'; left: Operand; operator: string; right: Operand }
  | { kind: 'in'; left: Operand; values: Operand[]; negate: boolean }
export interface DocumentMailMergeQuery { table: string; where?: Predicate; order: Array<{ column: string; descending: boolean }> }

/** Worker and host boundaries accept only the bounded, serializable file-query
 * grammar. Callers cannot bypass lexer budgets by supplying a hand-built AST. */
export function normalizeDocumentMailMergeQuery(input: unknown): DocumentMailMergeQuery {
  let nodes = 0, units = 0
  const record = (value: unknown): Record<string, unknown> => {
    if (!value || typeof value !== 'object' || Array.isArray(value)) throw new TypeError('原生邮件合并查询结构无效。')
    return value as Record<string, unknown>
  }
  const text = (value: unknown, empty = false): string => {
    if (typeof value !== 'string' || !empty && !value.trim() || (units += value.length) > 32768) throw new TypeError('原生邮件合并查询文本无效或超过预算。')
    return value
  }
  const operand = (input: unknown): Operand => {
    const value = record(input)
    if ('column' in value) return { column: text(value.column) }
    if (!('value' in value) || value.value !== null && typeof value.value !== 'boolean' && typeof value.value !== 'string'
      && (typeof value.value !== 'number' || !Number.isFinite(value.value))) throw new TypeError('原生邮件合并查询比较值无效。')
    if (typeof value.value === 'string') text(value.value, true)
    return { value: value.value as DocumentMailMergeValue }
  }
  const predicate = (input: unknown, depth: number): Predicate => {
    if (++nodes > 4096 || depth > 128) throw new RangeError('原生邮件合并条件树超过预算。')
    const value = record(input)
    if (value.kind === 'and' || value.kind === 'or') return { kind: value.kind, left: predicate(value.left, depth + 1), right: predicate(value.right, depth + 1) }
    if (value.kind === 'not') return { kind: 'not', child: predicate(value.child, depth + 1) }
    const left = operand(value.left)
    if (value.kind === 'compare') {
      if (typeof value.operator !== 'string' || !['=', '<>', '!=', '<', '>', '<=', '>=', 'LIKE'].includes(value.operator)) throw new TypeError('原生邮件合并查询比较符无效。')
      return { kind: 'compare', left, operator: value.operator, right: operand(value.right) }
    }
    if (typeof value.negate !== 'boolean') throw new TypeError('原生邮件合并查询条件无效。')
    if (value.kind === 'null') return { kind: 'null', left, negate: value.negate }
    if (value.kind === 'in' && Array.isArray(value.values) && value.values.length > 0 && value.values.length <= 512) {
      return { kind: 'in', left, negate: value.negate, values: value.values.map(operand) }
    }
    throw new TypeError('原生邮件合并查询条件无效。')
  }
  const source = record(input), table = text(source.table)
  if (!Array.isArray(source.order) || source.order.length > 512) throw new RangeError('原生邮件合并排序列超过预算。')
  const order = source.order.map(input => {
    const item = record(input)
    if (typeof item.descending !== 'boolean') throw new TypeError('原生邮件合并排序方向无效。')
    return { column: text(item.column), descending: item.descending }
  })
  return { table, order, ...(source.where === undefined ? {} : { where: predicate(source.where, 0) }) }
}

/** Native w:query selects rows from the explicitly imported file. This parser
 * has no database/network evaluator and never executes connection text. */
export function parseDocumentMailMergeQuery(source: string): DocumentMailMergeQuery {
  if (source.length > 32768) throw new RangeError('原生邮件合并查询超过预算。')
  const tokens: Token[] = []
  for (let index = 0; index < source.length;) {
    if (tokens.length > 4096) throw new RangeError('原生邮件合并查询超过令牌预算。')
    const char = source[index]!
    if (/\s/u.test(char)) { index++; continue }
    if (['[', '`', '"', "'"].includes(char)) {
      const closing = char === '[' ? ']' : char, literal = char === "'"
      let text = '', closed = false; index++
      while (index < source.length) {
        const next = source[index++]!
        if (next === closing) {
          if (source[index] === closing) { text += closing; index++; continue }
          closed = true; break
        }
        text += next
      }
      if (!closed) throw new TypeError('原生邮件合并查询引号未闭合。')
      tokens.push(literal ? { kind: 'value', text, value: text } : { kind: 'name', text }); continue
    }
    const rest = source.slice(index), numeric = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?/iu.exec(rest)
    if (numeric) {
      const value = Number(numeric[0]); if (!Number.isFinite(value)) throw new TypeError('原生邮件合并查询数值无效。')
      tokens.push({ kind: 'value', text: numeric[0], value }); index += numeric[0].length; continue
    }
    const name = /^[\p{L}_][\p{L}\p{N}_$.-]*/u.exec(rest)
    if (name) { tokens.push({ kind: 'word', text: name[0] }); index += name[0].length; continue }
    const symbol = /^(?:<>|!=|>=|<=|[=*(),;<>])/u.exec(rest)
    if (!symbol) throw new TypeError('原生邮件合并查询含不支持的语法。')
    tokens.push({ kind: 'symbol', text: symbol[0] }); index += symbol[0].length
  }
  let cursor = 0
  const is = (text: string) => tokens[cursor]?.kind !== 'name' && tokens[cursor]?.kind !== 'value' && tokens[cursor]?.text.toUpperCase() === text
  const take = (text: string) => { if (!is(text)) return false; cursor++; return true }
  const expect = (text: string) => { if (!take(text)) throw new TypeError(`原生邮件合并查询需要 ${text}。`) }
  const name = () => {
    const token = tokens[cursor++]
    if (!token || token.kind !== 'name' && token.kind !== 'word' || !token.text.trim()) throw new TypeError('原生邮件合并查询缺少列名或表名。')
    return token.text
  }
  const operand = (): Operand => {
    const token = tokens[cursor]
    if (!token) throw new TypeError('原生邮件合并查询缺少比较值。')
    if (token.kind === 'value') { cursor++; return { value: token.value! } }
    if (take('NULL')) return { value: null }
    if (take('TRUE')) return { value: true }
    if (take('FALSE')) return { value: false }
    return { column: name() }
  }
  const atomic = (depth: number): Predicate => {
    if (depth > 32) throw new RangeError('原生邮件合并条件超过 32 层。')
    if (take('NOT')) return { kind: 'not', child: atomic(depth + 1) }
    if (take('(')) { const value = expression(depth + 1); expect(')'); return value }
    const left = operand()
    if (take('IS')) { const negate = take('NOT'); expect('NULL'); return { kind: 'null', left, negate } }
    const negate = take('NOT')
    if (take('IN')) {
      expect('('); const values = [operand()]
      while (take(',')) { if (values.length >= 512) throw new RangeError('原生邮件合并 IN 列表超过预算。'); values.push(operand()) }
      expect(')'); return { kind: 'in', left, values, negate }
    }
    if (take('BETWEEN')) {
      const lower = operand(); expect('AND'); const upper = operand()
      const value: Predicate = { kind: 'and', left: { kind: 'compare', left, operator: '>=', right: lower }, right: { kind: 'compare', left, operator: '<=', right: upper } }
      return negate ? { kind: 'not', child: value } : value
    }
    let operator: string
    if (take('LIKE')) operator = 'LIKE'
    else {
      if (negate) throw new TypeError('原生邮件合并 NOT 后需要 IN、BETWEEN 或 LIKE。')
      operator = tokens[cursor++]?.text ?? ''
      if (!['=', '<>', '!=', '>', '<', '>=', '<='].includes(operator)) throw new TypeError('原生邮件合并查询比较符无效。')
    }
    const value: Predicate = { kind: 'compare', left, operator, right: operand() }
    return negate ? { kind: 'not', child: value } : value
  }
  const conjunction = (depth: number): Predicate => {
    let value = atomic(depth)
    while (take('AND')) value = { kind: 'and', left: value, right: atomic(depth) }
    return value
  }
  const expression = (depth: number): Predicate => {
    let value = conjunction(depth)
    while (take('OR')) value = { kind: 'or', left: value, right: conjunction(depth) }
    return value
  }
  expect('SELECT'); expect('*'); expect('FROM')
  const table = name(), where = take('WHERE') ? expression(0) : undefined, order: DocumentMailMergeQuery['order'] = []
  if (take('ORDER')) {
    expect('BY')
    do { const column = name(), descending = take('DESC'); if (!descending) take('ASC'); order.push({ column, descending }) } while (take(','))
  }
  take(';')
  if (cursor !== tokens.length) throw new TypeError('原生邮件合并查询仍有不支持的语句。')
  return normalizeDocumentMailMergeQuery({ table, where, order })
}

type Truth = boolean | null
const negate = (value: Truth): Truth => value === null ? null : !value

export async function applyDocumentMailMergeQuery(data: DocumentMailMergeData, query: DocumentMailMergeQuery,
  check: () => void): Promise<DocumentMailMergeData> {
  check()
  query = normalizeDocumentMailMergeQuery(query)
  const columns = new Map(data.fields.map((field, index) => [field.toLocaleLowerCase('en-US'), index]))
  const column = (name: string) => {
    const index = columns.get(name.toLocaleLowerCase('en-US'))
    if (index === undefined) throw new RangeError(`邮件合并查询列不存在：${name}`)
    return index
  }
  const bind = (operand: Operand) => 'column' in operand ? { index: column(operand.column) } : operand
  const value = (operand: ReturnType<typeof bind>, row: DocumentMailMergeData['records'][number]) => 'index' in operand ? row[operand.index]! : operand.value
  const collator = new Intl.Collator('en-US', { sensitivity: 'accent' })
  const compare = (left: Exclude<DocumentMailMergeValue, null>, right: Exclude<DocumentMailMergeValue, null>) => {
    const numeric = typeof left !== 'string' || typeof right !== 'string'
    if (numeric && String(left).trim() && String(right).trim() && Number.isFinite(Number(left)) && Number.isFinite(Number(right))) return Number(left) - Number(right)
    return collator.compare(String(left), String(right))
  }
  let steps = 0
  const spend = () => { if (++steps > 20_000_000) throw new RangeError('原生邮件合并查询超过计算预算。') }
  const like = (left: string, right: string) => {
    const text = [...left.toLocaleLowerCase('en-US')], mask = [...right.toLocaleLowerCase('en-US')]
    let at = 0, index = 0, star = -1, retry = 0
    while (at < text.length) {
      spend()
      if (mask[index] === '%') { star = index++; retry = at }
      else if (mask[index] === '_' || mask[index] === text[at]) { at++; index++ }
      else if (star >= 0) { index = star + 1; at = ++retry }
      else return false
    }
    while (mask[index] === '%') index++
    return index === mask.length
  }
  type Test = (row: DocumentMailMergeData['records'][number]) => Truth
  const compile = (predicate: Predicate, depth = 0): Test => {
    if (depth > 128) throw new RangeError('原生邮件合并条件树超过预算。')
    if (predicate.kind === 'and' || predicate.kind === 'or') {
      const left = compile(predicate.left, depth + 1), right = compile(predicate.right, depth + 1)
      return row => { spend(); const a = left(row), b = right(row); return predicate.kind === 'and'
        ? a === false || b === false ? false : a === null || b === null ? null : true
        : a === true || b === true ? true : a === null || b === null ? null : false }
    }
    if (predicate.kind === 'not') { const child = compile(predicate.child, depth + 1); return row => negate(child(row)) }
    const left = bind(predicate.left)
    if (predicate.kind === 'null') return row => { spend(); return (value(left, row) === null) !== predicate.negate }
    if (predicate.kind === 'in') {
      const entries = predicate.values.map(bind)
      return row => {
        const current = value(left, row); if (current === null) return null
        let result: Truth = false
        for (const entry of entries) { spend(); const other = value(entry, row); if (other === null) result = null; else if (compare(current, other) === 0) { result = true; break } }
        return predicate.negate ? negate(result) : result
      }
    }
    const right = bind(predicate.right)
    return row => {
      spend(); const a = value(left, row), b = value(right, row)
      if (a === null || b === null) return null
      if (predicate.operator === 'LIKE') return like(String(a), String(b))
      const order = compare(a, b)
      switch (predicate.operator) {
        case '=': return order === 0
        case '<>': case '!=': return order !== 0
        case '>': return order > 0
        case '<': return order < 0
        case '>=': return order >= 0
        case '<=': return order <= 0
        default: throw new TypeError('原生邮件合并查询比较符无效。')
      }
    }
  }
  const test = query.where && compile(query.where), orders = query.order.map(item => ({ ...item, index: column(item.column) }))
  let records: DocumentMailMergeData['records'] = []
  for (const [index, row] of data.records.entries()) {
    if (!test || test(row) === true) records.push(row)
    if (index % 256 === 255) { await new Promise<void>(resolve => setTimeout(resolve, 0)); check() }
  }
  if (orders.length) {
    const compareRows = (a: typeof records[number], b: typeof records[number]) => {
      for (const order of orders) { spend(); const left = a[order.index]!, right = b[order.index]!
        const result = left === right ? 0 : left === null ? -1 : right === null ? 1 : compare(left, right)
        if (result) return order.descending ? -result : result }
      return 0
    }
    // Stable bottom-up merge passes yield between bounded runs.
    let buffer = new Array<typeof records[number]>(records.length)
    for (let width = 1; width < records.length; width *= 2) {
      for (let from = 0; from < records.length; from += width * 2) {
        const middle = Math.min(from + width, records.length), end = Math.min(from + width * 2, records.length)
        let a = from, b = middle
        for (let out = from; out < end; out++) {
          buffer[out] = b >= end || a < middle && compareRows(records[a]!, records[b]!) <= 0 ? records[a++]! : records[b++]!
          if (out % 4096 === 4095) { await new Promise<void>(resolve => setTimeout(resolve, 0)); check() }
        }
      }
      const previous = records; records = buffer; buffer = previous
    }
  }
  check(); return { ...data, records }
}
