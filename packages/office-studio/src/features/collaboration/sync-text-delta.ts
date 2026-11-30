import { OfficeServerError, type SyncMutation, type SyncPath } from './office-server-protocol'

/** Keep this component algebra aligned with office-server/src/text_delta.rs.
 * Later splices in a transaction address the earlier splice's result. */
type TextMutation = Extract<SyncMutation, { kind: 'text' }>
type Component = { kind: 'retain'; length: number } | { kind: 'delete'; length: number } | { kind: 'insert'; text: string }
const size = (component: Component): number => component.kind === 'insert' ? component.text.length : component.length
function fail(message: string): never { throw new OfficeServerError('REVISION_CONFLICT', message, 409) }
function safe(value: number): number { if (!Number.isSafeInteger(value)) fail('文本事务长度超出安全整数。'); return value }
function push(output: Component[], component: Component): void {
  if (!size(component)) return
  const last = output.at(-1)
  // At one source position insert precedes delete. This is semantically the
  // same replacement, and makes concurrent insertion ties deterministic.
  if (component.kind === 'insert' && last?.kind === 'delete') {
    output.pop(); push(output, component); output.push(last); return
  }
  if (last?.kind === 'insert' && component.kind === 'insert') last.text += component.text
  else if (last && last.kind !== 'insert' && component.kind !== 'insert' && last.kind === component.kind) last.length = safe(last.length + component.length)
  else output.push(component)
}
function boundary(text: string, at: number): boolean {
  return at >= 0 && at <= text.length && (at === 0 || at === text.length
    || !(text.charCodeAt(at - 1) >= 0xd800 && text.charCodeAt(at - 1) <= 0xdbff && text.charCodeAt(at) >= 0xdc00 && text.charCodeAt(at) <= 0xdfff))
}
class Components {
  private offset = 0
  private readonly values: Component[];
  constructor(values: Component[]) {
    this.values = values;
    }
  get first(): Component | undefined { return this.values[this.offset] }
  get empty(): boolean { return this.offset >= this.values.length }
  pop(): Component { const value = this.first; if (!value) fail('文本事务分量不完整。'); this.offset++; return value }
  take(length: number): Component {
    const component = this.first
    if (!component || length > size(component) || length <= 0) fail('文本事务分量长度无效。')
    if (component.kind === 'insert') {
      if (!boundary(component.text, length)) fail('文本事务切开了 UTF-16 字符。')
      const text = component.text.slice(0, length)
      if (length < component.text.length) this.values[this.offset] = { kind: 'insert', text: component.text.slice(length) }
      else this.offset++
      return { kind: 'insert', text }
    }
    const result: Component = { kind: component.kind, length }
    if (length < component.length) this.values[this.offset] = { kind: component.kind, length: component.length - length }
    else this.offset++
    return result
  }
}
function minimumSource(operations: TextMutation[]): number {
  let difference = 0, required = 0
  for (const operation of operations) {
    required = Math.max(required, safe(safe(operation.offset + operation.delete) - difference))
    difference = safe(difference + operation.insert.length - operation.delete)
  }
  return Math.max(0, required)
}
function compose(a: Component[], b: Component[]): Component[] {
  const left = new Components(a), right = new Components(b), output: Component[] = []
  while (!left.empty || !right.empty) {
    if (right.first?.kind === 'insert') { push(output, right.pop()); continue }
    if (left.first?.kind === 'delete') { push(output, left.pop()); continue }
    if (!left.first || !right.first) fail('文本组合缺少共同的源长度。')
    const length = Math.min(size(left.first), size(right.first)), one = left.take(length), two = right.take(length)
    if (one.kind === 'retain' && two.kind === 'retain') push(output, { kind: 'retain', length })
    else if (one.kind === 'retain' && two.kind === 'delete') push(output, { kind: 'delete', length })
    else if (one.kind === 'insert' && two.kind === 'retain') push(output, one)
    else if (!(one.kind === 'insert' && two.kind === 'delete')) fail('文本组合分量无效。')
  }
  return output
}
function delta(operations: TextMutation[], source: number): Component[] {
  let output: Component[] = source ? [{ kind: 'retain', length: source }] : [], length = source
  for (const operation of operations) {
    const end = safe(operation.offset + operation.delete)
    if (operation.offset < 0 || operation.delete < 0 || end > length) fail('文本事务位置超出其当前作者。')
    const splice: Component[] = []
    push(splice, { kind: 'retain', length: operation.offset }); push(splice, { kind: 'delete', length: operation.delete })
    push(splice, { kind: 'insert', text: operation.insert }); push(splice, { kind: 'retain', length: length - end })
    output = compose(output, splice); length = safe(length - operation.delete + operation.insert.length)
  }
  return output
}
function transform(a: Component[], b: Component[], first: boolean): Component[] {
  const left = new Components(a), right = new Components(b), output: Component[] = []
  while (!left.empty || !right.empty) {
    if (left.first?.kind === 'insert' && (first || right.first?.kind !== 'insert')) { push(output, left.pop()); continue }
    if (right.first?.kind === 'insert') { push(output, { kind: 'retain', length: size(right.pop()) }); continue }
    if (!left.first || !right.first) fail('文本变换不属于同一源版本。')
    const length = Math.min(size(left.first), size(right.first)), one = left.take(length), two = right.take(length)
    if (one.kind === 'retain' && two.kind === 'retain') push(output, { kind: 'retain', length })
    else if (one.kind === 'delete' && two.kind === 'retain') push(output, { kind: 'delete', length })
    else if (!((one.kind === 'retain' || one.kind === 'delete') && two.kind === 'delete')) fail('文本变换分量无效。')
  }
  return output
}
const samePath = (a: SyncPath, b: SyncPath): boolean => a.length === b.length && a.every((segment, index) => segment.kind === b[index]?.kind && segment.value === b[index]?.value)

/** Applies to one exact text author only; the caller groups paths and rejects
 * overlapping structural mutations before invoking this function. */
export function transformSyncTextMutations(incoming: SyncMutation[], remote: SyncMutation[], afterTie: boolean): SyncMutation[] | undefined {
  if (!incoming.length || !remote.length || !incoming.every((value): value is TextMutation => value.kind === 'text')
    || !remote.every((value): value is TextMutation => value.kind === 'text')) return undefined
  const path = incoming[0]!.path
  if (![...incoming, ...remote].every(value => samePath(value.path, path))) return undefined
  const source = Math.max(minimumSource(incoming), minimumSource(remote)), output = transform(delta(incoming, source), delta(remote, source), !afterTie)
  const result: TextMutation[] = []; let offset = 0
  const copyPath = (): SyncPath => path.map(segment => ({ ...segment }))
  for (const component of output) {
    if (component.kind === 'retain') offset = safe(offset + component.length)
    else if (component.kind === 'delete') result.push({ kind: 'text', path: copyPath(), offset, delete: component.length, insert: '' })
    else {
      const last = result.at(-1)
      if (last && last.offset === offset && !last.insert) last.insert = component.text
      else result.push({ kind: 'text', path: copyPath(), offset, delete: 0, insert: component.text })
      offset = safe(offset + component.text.length)
    }
  }
  return result
}
