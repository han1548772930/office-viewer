import { cloneSyncValue, decodeSyncMutation, OfficeServerError, syncRecord, type SyncChangeset, type SyncMutation, type SyncPath,
  type SyncPathSegment, type SyncRecord, type SyncValue } from './office-server-protocol'
import { transformSyncTextMutations } from './sync-text-delta'

const key = (value: string): SyncPathSegment => ({ kind: 'key', value })
const identity = (value: string): SyncPathSegment => ({ kind: 'id', value })
export function syncEquivalent(left: unknown, right: unknown): boolean {
  if (left === right) return true
  if (Array.isArray(left) || Array.isArray(right)) return Array.isArray(left) && Array.isArray(right) && left.length === right.length && left.every((item, index) => syncEquivalent(item, right[index]))
  if (!left || !right || typeof left !== 'object' || typeof right !== 'object') return false
  const a = Object.keys(left), b = Object.keys(right)
  return a.length === b.length && a.every(name => Object.hasOwn(right, name) && syncEquivalent(Reflect.get(left, name), Reflect.get(right, name)))
}
function fail(message: string): never { throw new OfficeServerError('REVISION_CONFLICT', message, 409) }
function read(value: SyncValue, path: SyncPath): SyncValue {
  let current = value
  for (const segment of path) {
    let next: SyncValue | undefined
    if (segment.kind === 'key') { syncRecord(current); next = Object.hasOwn(current, segment.value) ? current[segment.value] : undefined }
    else if (Array.isArray(current)) next = segment.kind === 'id' ? current.find(item => item && typeof item === 'object' && !Array.isArray(item) && item.id === segment.value) : current[segment.value]
    if (next === undefined) fail('同步变更的当前作者已删除或移动。')
    current = next
  }
  return current
}
function boundary(text: string, position: number): boolean {
  if (position < 0 || position > text.length) return false
  return position === 0 || position === text.length || !(text.charCodeAt(position - 1) >= 0xd800 && text.charCodeAt(position - 1) <= 0xdbff
    && text.charCodeAt(position) >= 0xdc00 && text.charCodeAt(position) <= 0xdfff)
}
function applyOne(model: SyncRecord, mutation: SyncMutation): void {
  if (mutation.path[0]?.kind === 'key' && ['id', 'kind'].includes(mutation.path[0].value)) fail('同步变更不能替换文档身份。')
  if (mutation.kind === 'insert') {
    const items = read(model, mutation.path), value = cloneSyncValue(mutation.value)
    if (!Array.isArray(items) || !value || typeof value !== 'object' || Array.isArray(value) || typeof value.id !== 'string') fail('新增作者必须具有稳定 ID。')
    if (items.some(item => item && typeof item === 'object' && !Array.isArray(item) && item.id === value.id)) fail('新增作者的 ID 已存在。')
    const before = mutation.beforeId == null ? -1 : items.findIndex(item => item && typeof item === 'object' && !Array.isArray(item) && item.id === mutation.beforeId)
    if (mutation.beforeId != null && before < 0) fail('同步插入的相邻作者已删除。')
    items.splice(before < 0 ? items.length : before, 0, value); return
  }
  const path = mutation.path.slice(0, -1), last = mutation.path.at(-1)!, parent = read(model, path)
  let next: SyncValue | undefined = mutation.kind === 'set' ? cloneSyncValue(mutation.value) : undefined
  if (mutation.kind === 'text') {
    const text = read(model, mutation.path), end = mutation.offset + mutation.delete
    if (typeof text !== 'string' || !Number.isSafeInteger(end) || !boundary(text, mutation.offset) || !boundary(text, end)) fail('同步文本位置超界或切开了 UTF-16 字符。')
    next = text.slice(0, mutation.offset) + mutation.insert + text.slice(end)
  }
  if (last.kind === 'key') {
    syncRecord(parent)
    if (next === undefined) delete parent[last.value]
    else parent[last.value] = next
  } else {
    if (!Array.isArray(parent)) fail('同步数组作者不存在。')
    const index = last.kind === 'index' ? last.value : parent.findIndex(item => item && typeof item === 'object' && !Array.isArray(item) && item.id === last.value)
    if (index < 0 || index >= parent.length) fail('同步数组作者已删除。')
    if (next === undefined) parent.splice(index, 1)
    else { if (last.kind === 'id' && (!next || typeof next !== 'object' || Array.isArray(next) || next.id !== last.value)) fail('同步替换不能更改作者 ID。'); parent[index] = next }
  }
}
export function applySyncMutations(model: SyncRecord, mutations: readonly SyncMutation[]): SyncRecord {
  const candidate = cloneSyncValue(model); syncRecord(candidate)
  for (const mutation of mutations) applyOne(candidate, decodeSyncMutation(mutation))
  return candidate
}
function textMutation(before: string, after: string, path: SyncPath): SyncMutation {
  let start = 0
  while (start < before.length && start < after.length && before[start] === after[start]) start++
  while (!boundary(before, start) || !boundary(after, start)) start--
  let endA = before.length, endB = after.length
  while (endA > start && endB > start && before[endA - 1] === after[endB - 1]) { endA--; endB-- }
  while (!boundary(before, endA) || !boundary(after, endB)) { endA++; endB++ }
  return { kind: 'text', path, offset: start, delete: endA - start, insert: after.slice(start, endB) }
}
/** Diff canonical authors, addressing collections by stable identities. */
export function diffSyncModels(before: SyncRecord, after: SyncRecord, maxMutations = 100_000): SyncMutation[] {
  if (before.id !== after.id || before.kind !== after.kind) fail('同步差异的文档身份不同。')
  const changes: SyncMutation[] = []
  const push = (mutation: SyncMutation) => { if (changes.length >= maxMutations) throw new OfficeServerError('RESOURCE_LIMIT', '同步差异超过变更预算。'); changes.push(mutation) }
  function visit(a: SyncValue, b: SyncValue, path: SyncPath): void {
    if (syncEquivalent(a, b)) return
    if (typeof a === 'string' && typeof b === 'string') { push(textMutation(a, b, path)); return }
    if (Array.isArray(a) && Array.isArray(b)) {
      const ids = (items: SyncValue[]): string[] | undefined => {
        const result = items.map(item => item && typeof item === 'object' && !Array.isArray(item) && typeof item.id === 'string' ? item.id : undefined)
        return result.every((id): id is string => typeof id === 'string') && new Set(result).size === result.length ? result : undefined
      }
      const oldIds = ids(a), newIds = ids(b)
      if (oldIds && newIds) {
        const oldSet = new Set(oldIds), newSet = new Set(newIds), commonOld = oldIds.filter(id => newSet.has(id)), commonNew = newIds.filter(id => oldSet.has(id))
        if (syncEquivalent(commonOld, commonNew)) {
          for (const id of oldIds) if (!newSet.has(id)) push({ kind: 'remove', path: [...path, identity(id)] })
          for (let i = b.length - 1; i >= 0; i--) if (!oldSet.has(newIds[i]!)) push({ kind: 'insert', path, value: b[i]!, ...(i + 1 < b.length ? { beforeId: newIds[i + 1]! } : {}) })
          const old = new Map(oldIds.map((id, index) => [id, a[index]!]))
          for (let i = 0; i < b.length; i++) if (old.has(newIds[i]!)) visit(old.get(newIds[i]!)!, b[i]!, [...path, identity(newIds[i]!)])
          return
        }
      }
    } else if (a && b && typeof a === 'object' && typeof b === 'object' && !Array.isArray(a) && !Array.isArray(b)) {
      for (const name of Object.keys(a)) if (!Object.hasOwn(b, name)) push({ kind: 'remove', path: [...path, key(name)] })
      for (const name of Object.keys(b)) {
        if (!Object.hasOwn(a, name)) push({ kind: 'set', path: [...path, key(name)], value: b[name]! })
        else visit(a[name]!, b[name]!, [...path, key(name)])
      }
      return
    }
    if (!path.length) fail('同步差异不能替换整个文档身份。')
    push({ kind: 'set', path, value: cloneSyncValue(b) })
  }
  visit(before, after, [])
  return changes
}
function prefix(left: SyncPath, right: SyncPath): boolean { return left.length <= right.length && left.every((segment, i) => segment.kind === right[i]?.kind && segment.value === right[i]?.value) }
function samePath(left: SyncPath, right: SyncPath): boolean { return left.length === right.length && prefix(left, right) }
type SyncIdentity = Pick<SyncChangeset, 'clientId' | 'transactionId'>
const later = (a: SyncIdentity, b: SyncIdentity): boolean => a.clientId > b.clientId || a.clientId === b.clientId && a.transactionId > b.transactionId
/** Mirrors the server's explicit-conflict transform; unsupported structural
 * intersections stop publication and retain the original durable request. */
export function rebaseSyncMutations(incoming: readonly SyncMutation[], remote: readonly SyncMutation[], localIdentity: SyncIdentity, remoteIdentity: SyncIdentity): SyncMutation[] {
  let transformed = incoming.map(decodeSyncMutation)
  const textPaths = new Map(transformed.filter(item => item.kind === 'text').map(item => [JSON.stringify(item.path), item.path]))
  for (const path of textPaths.values()) {
    const remoteText = remote.filter(item => item.kind === 'text' && samePath(item.path, path))
    if (!remoteText.length) continue
    if ([...transformed, ...remote].some(item => item.kind !== 'text' && (prefix(item.path, path) || prefix(path, item.path)))) fail('同一事务含相交的文本和结构修改，需要明确合并。')
    const localText = transformed.filter(item => item.kind === 'text' && samePath(item.path, path)),
      replacement = transformSyncTextMutations(localText, remoteText, later(localIdentity, remoteIdentity))
    if (!replacement) fail('同步文字事务不能按共同源版本组合。')
    let inserted = false
    transformed = transformed.flatMap(item => {
      if (item.kind !== 'text' || !samePath(item.path, path)) return [item]
      if (inserted) return []
      inserted = true; return replacement
    })
  }
  for (const other of remote) {
    const next: SyncMutation[] = []
    for (const mutation of transformed) {
      const a = mutation.path, b = other.path
      if (!prefix(a, b) && !prefix(b, a)) { next.push(mutation); continue }
      if (samePath(a, b) && mutation.kind === 'text' && other.kind === 'text') { next.push(mutation); continue }
      if (samePath(a, b) && mutation.kind === 'insert' && other.kind === 'insert'
        && mutation.value && typeof mutation.value === 'object' && !Array.isArray(mutation.value)
        && other.value && typeof other.value === 'object' && !Array.isArray(other.value) && typeof other.value.id === 'string'
        && mutation.value.id !== other.value.id) {
        next.push((mutation.beforeId ?? null) === (other.beforeId ?? null) && !later(localIdentity, remoteIdentity)
          ? { ...mutation, beforeId: other.value.id } : mutation)
        continue
      }
      const target = a[other.path.length]
      if (other.kind === 'insert' && other.value && typeof other.value === 'object' && !Array.isArray(other.value)
        && (target?.kind === 'id' && target.value !== other.value.id || mutation.kind === 'insert' && samePath(a, b)
          && mutation.value && typeof mutation.value === 'object' && !Array.isArray(mutation.value) && mutation.value.id !== other.value.id)) { next.push(mutation); continue }
      if (syncEquivalent(mutation, other)) continue
      fail('并发结构或同一属性修改需要明确合并，未确认内容已保留。')
    }
    transformed = next
  }
  return transformed
}
/** Used by the same local history entry after remote updates. It never rewinds
 * a server revision or substitutes an earlier whole-document snapshot. */
export function mergeSyncHistory(base: SyncRecord, target: SyncRecord, current: SyncRecord, transactionId: string): SyncRecord {
  const original = diffSyncModels(base, target), changes = diffSyncModels(base, current)
  const mutations = rebaseSyncMutations(original, changes, { clientId: 'local-history', transactionId }, { clientId: 'current-author', transactionId: 'confirmed-and-local' })
  return applySyncMutations(current, mutations)
}
