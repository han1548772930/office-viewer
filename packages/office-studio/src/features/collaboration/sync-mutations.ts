import { cloneSyncValue, decodeSyncMutation, OfficeServerError, syncRecord, type SyncChangeset, type SyncMutation, type SyncPath,
  type SyncPathSegment, type SyncRecord, type SyncValue } from './office-server-protocol'
import { transformSyncTextMutations } from './sync-text-delta'
import { rebaseLiteralSheetCells } from './sync-sheet-cells'
import { assertDocumentRevisionReplay, mergeCreatedDocumentRevisionCollection } from './sync-document-revisions'
import { originalSyncPath, readSyncValue, relocateSyncPath, syncAuthorId, syncMoveSource, syncPathPrefix, transformSyncMoveSequence, transformSyncStructure } from './sync-structural-mutations'

const key = (value: string): SyncPathSegment => ({ kind: 'key', value })
const identity = (value: string): SyncPathSegment => ({ kind: 'id', value })
const drawingCollections = new Set(['shapes', 'images', 'charts', 'slicers', 'timelines'])
const drawingPlacementFields = new Set(['geometry', 'placement', 'frame', 'officeShapeTransform', 'anchor', 'endAnchor', 'transform'])
const oleSources = new Set(['officeNativeEmbeddedSource', 'officeOleAttachment'])

function drawingOwnerLength(path: SyncPath): number {
  const start = path[0]?.kind === 'key' && path[0].value === 'sheets' && path[1]?.kind === 'id' ? 2 : 0
  const collection = path[start], member = path[start + 1]
  if (collection?.kind !== 'key') return 0
  if (drawingCollections.has(collection.value) && member?.kind === 'id') return start + 2
  return collection.value === 'drawingState' && member?.kind === 'key' && member.value === 'groups'
    && path[start + 2]?.kind === 'id' ? start + 3 : 0
}

function opaqueSyncString(path: SyncPath): boolean {
  if (path.some(part => part.kind === 'key' && (oleSources.has(part.value) || part.value === 'officeOleAttachments'))) return true
  const owner = drawingOwnerLength(path), field = path[owner], leaf = path.at(-1)
  return !!owner && field?.kind === 'key' && !['name', 'description', 'text'].includes(field.value)
    && !(field.value === 'shapeData' && leaf?.kind === 'key' && leaf.value === 'text')
}

function attachmentOwnerLength(path: SyncPath): number {
  return path.findIndex((part, index) => {
    if (part.kind !== 'key' || path[index - 1]?.kind !== 'key' || path[index - 1]?.value !== 'metadata') return false
    const field = path[index + 1]
    return part.value === 'officeNativeEmbeddedSource' && (!field || field.kind === 'key' && ['packageFileIds', 'legacyPackageFileIds', 'package'].includes(field.value))
      || part.value === 'officeOleAttachment' && (!field || field.kind === 'key' && field.value === 'attachmentId')
  })
}

function overlappingDrawingEdits(left: SyncPath, right: SyncPath): boolean {
  const length = drawingOwnerLength(left), a = left[length], b = right[length]
  if (length && a?.kind === 'key' && b?.kind === 'key' && drawingPlacementFields.has(a.value) && drawingPlacementFields.has(b.value)
    && length === drawingOwnerLength(right) && prefix(left.slice(0, length), right)) return true
  const attachment = attachmentOwnerLength(left)
  return attachment > 0 && attachment === attachmentOwnerLength(right) && prefix(left.slice(0, attachment), right)
}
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
  if (mutation.path.some(part => part.kind === 'index') || mutation.kind === 'move' && mutation.fromPath?.some(part => part.kind === 'index')) {
    throw new OfficeServerError('POSITIONAL_MUTATION_UNSUPPORTED', '可编辑作者数组须使用稳定 ID。', 409)
  }
  if (mutation.path[0]?.kind === 'key' && ['id', 'kind'].includes(mutation.path[0].value)) fail('同步变更不能替换文档身份。')
  if (mutation.kind === 'move') {
    const source = syncMoveSource(mutation)
    if (syncPathPrefix(source, mutation.path) || mutation.beforeId === mutation.id) fail('同步移动不能把作者移入自身或以自身作为相邻作者。')
    const from = read(model, mutation.fromPath ?? mutation.path), into = read(model, mutation.path)
    if (!Array.isArray(from) || !Array.isArray(into)) fail('同步移动需要真实的源和目标作者集合。')
    const index = from.findIndex(item => syncAuthorId(item) === mutation.id)
    if (index < 0 || from.filter(item => syncAuthorId(item) === mutation.id).length !== 1) fail('同步移动的作者缺失或身份重复。')
    if (from !== into && into.some(item => syncAuthorId(item) === mutation.id)) fail('同步移动的目标已包含该作者。')
    if (mutation.beforeId != null && !into.some(item => syncAuthorId(item) === mutation.beforeId)) fail('同步移动的相邻作者已删除。')
    const value = from.splice(index, 1)[0]!
    const before = mutation.beforeId == null ? into.length : into.findIndex(item => syncAuthorId(item) === mutation.beforeId)
    into.splice(before, 0, value)
    return
  }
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
export function prepareSyncTransaction(model: SyncRecord, mutations: readonly SyncMutation[]): { model: SyncRecord; mutations: SyncMutation[] } {
  const candidate = cloneSyncValue(model); syncRecord(candidate)
  const prepared: SyncMutation[] = []
  for (const raw of mutations) {
    let mutation = decodeSyncMutation(raw)
    const source = mutation.kind === 'move' ? syncMoveSource(mutation) : mutation.kind === 'remove' ? mutation.path : undefined
    const author = source?.at(-1)
    if (source && author?.kind === 'id') {
      const collection = read(candidate, source.slice(0, -1))
      if (!Array.isArray(collection)) fail('作者的源集合不存在。')
      const at = collection.findIndex(value => syncAuthorId(value) === author.value)
      if (at < 0 || collection.filter(value => syncAuthorId(value) === author.value).length !== 1) fail('作者的源身份缺失或重复。')
      const nextId = syncAuthorId(collection[at + 1] ?? null) ?? null
      if (mutation.kind === 'remove' || mutation.kind === 'move') mutation = { ...mutation, nextId }
    }
    applyOne(candidate, mutation); prepared.push(mutation)
  }
  return { model: candidate, mutations: prepared }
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
    if (typeof a === 'string' && typeof b === 'string' && !opaqueSyncString(path)) { push(textMutation(a, b, path)); return }
    if (Array.isArray(a) && Array.isArray(b)) {
      const ids = (items: SyncValue[]): string[] | undefined => {
        const result = items.map(item => item && typeof item === 'object' && !Array.isArray(item) && typeof item.id === 'string' ? item.id : undefined)
        return result.every((id): id is string => typeof id === 'string') && new Set(result).size === result.length ? result : undefined
      }
      const oldIds = ids(a), newIds = ids(b)
      if (oldIds && newIds) {
        const oldSet = new Set(oldIds), newSet = new Set(newIds), order = [...oldIds]
        {
          for (const id of oldIds) if (!newSet.has(id)) {
            const at = order.indexOf(id)
            push({ kind: 'remove', path: [...path, identity(id)], nextId: order[at + 1] ?? null })
            order.splice(at, 1)
          }
          for (let i = b.length - 1; i >= 0; i--) {
            const id = newIds[i]!, beforeId = newIds[i + 1] ?? null, at = order.indexOf(id)
            if (!oldSet.has(id)) push({ kind: 'insert', path, value: b[i]!, beforeId })
            else if ((order[at + 1] ?? null) !== beforeId) push({ kind: 'move', path, id, beforeId, nextId: order[at + 1] ?? null })
            else continue
            if (at >= 0) order.splice(at, 1)
            order.splice(beforeId == null ? order.length : order.indexOf(beforeId), 0, id)
          }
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
  const removals = new Map<string, { index: number; mutation: Extract<SyncMutation, { kind: 'remove' }>; value: SyncValue }>()
  const duplicates = new Set<string>()
  changes.forEach((mutation, index) => {
    const last = mutation.path.at(-1)
    if (mutation.kind !== 'remove' || last?.kind !== 'id') return
    const value = readSyncValue(before, mutation.path)
    if (value === undefined) return
    if (removals.has(last.value)) duplicates.add(last.value)
    removals.set(last.value, { index, mutation, value })
  })
  const replacements = new Map<number, SyncMutation>(), removed = new Set<number>(), inserted = new Set<string>()
  const insertionCounts = new Map<string, number>()
  for (const mutation of changes) if (mutation.kind === 'insert') {
    const id = syncAuthorId(mutation.value)
    if (id) insertionCounts.set(id, (insertionCounts.get(id) ?? 0) + 1)
  }
  const originalLength = changes.length
  for (let index = 0; index < originalLength; index++) {
    const mutation = changes[index]!
    if (mutation.kind !== 'insert') continue
    const id = syncAuthorId(mutation.value), source = id ? removals.get(id) : undefined
    if (!id || !source || duplicates.has(id) || insertionCounts.get(id) !== 1 || inserted.has(id)
      || !Array.isArray(readSyncValue(before, mutation.path)) || prefix(source.mutation.path, mutation.path)) continue
    replacements.set(index, { kind: 'move', path: mutation.path, fromPath: source.mutation.path.slice(0, -1), id,
      beforeId: mutation.beforeId, nextId: source.mutation.nextId })
    removed.add(source.index); inserted.add(id)
    visit(source.value, mutation.value, [...mutation.path, identity(id)])
  }
  return changes.flatMap((mutation, index) => removed.has(index) ? [] : [replacements.get(index) ?? mutation])
}
function prefix(left: SyncPath, right: SyncPath): boolean { return left.length <= right.length && left.every((segment, i) => segment.kind === right[i]?.kind && segment.value === right[i]?.value) }
function samePath(left: SyncPath, right: SyncPath): boolean { return left.length === right.length && prefix(left, right) }
type SyncIdentity = Pick<SyncChangeset, 'clientId' | 'transactionId'>
function compareIdentity(a: string, b: string): number {
  const left = Array.from(a, part => part.codePointAt(0)!), right = Array.from(b, part => part.codePointAt(0)!)
  for (let index = 0; index < Math.min(left.length, right.length); index++) if (left[index] !== right[index]) return left[index]! - right[index]!
  return left.length - right.length
}
const later = (a: SyncIdentity, b: SyncIdentity): boolean => compareIdentity(a.clientId, b.clientId) > 0
  || a.clientId === b.clientId && compareIdentity(a.transactionId, b.transactionId) > 0
/** Mirrors the server's explicit-conflict transform; unsupported structural
 * intersections stop publication and retain the original durable request. */
export function rebaseSyncMutations(incoming: readonly SyncMutation[], remote: readonly SyncMutation[], localIdentity: SyncIdentity, remoteIdentity: SyncIdentity): SyncMutation[] {
  let transformed = incoming.map(decodeSyncMutation)
  assertDocumentRevisionReplay(transformed, remote, syncEquivalent)
  // Reorders retain their source successor, allowing an exact inverse without
  // replacing author objects. Replay concurrent reorder transactions in one
  // identity order, including when several moves constrain the same neighbour.
  const reorderPath = incoming[0]?.path
  if (reorderPath && incoming.length && remote.length && [...incoming, ...remote].every(item => item.kind === 'move'
    && samePath(item.path, reorderPath) && samePath(item.fromPath ?? item.path, reorderPath))) {
    if (later(localIdentity, remoteIdentity)) return transformed
    const reverse: SyncMutation[] = [...remote].reverse().map(item => {
      if (item.kind !== 'move') throw new Error('Reorder transaction changed during rebasing')
      return { kind: 'move', path: item.path, id: item.id, beforeId: item.nextId ?? null }
    })
    return [...reverse, ...transformed, ...remote.map(decodeSyncMutation)]
  }
  const remoteMoves = remote.filter((item): item is Extract<SyncMutation, { kind: 'move' }> => item.kind === 'move')
  for (const move of remoteMoves) transformed = transformSyncMoveSequence(transformed, move, later(localIdentity, remoteIdentity))
  const locatedRemote = remote.map(item => item.kind === 'move' ? item : { ...item,
    path: remoteMoves.reduce((path, move) => relocateSyncPath(path, move), item.path) })
  for (const removal of locatedRemote.filter(item => item.kind === 'remove')) {
    transformed = transformed.flatMap(item => transformSyncStructure(item, removal, later(localIdentity, remoteIdentity)) ?? [item])
  }
  const ownMoves = transformed.filter((item): item is Extract<SyncMutation, { kind: 'move' }> => item.kind === 'move')
  const sourcePath = (path: SyncPath): SyncPath => originalSyncPath(path, ownMoves)
  const textPaths = new Map<string, { path: SyncPath; outputPath: SyncPath }>()
  for (const item of transformed) if (item.kind === 'text') {
    const path = sourcePath(item.path), key = JSON.stringify(path)
    if (!textPaths.has(key)) textPaths.set(key, { path, outputPath: item.path })
  }
  for (const { path, outputPath } of textPaths.values()) {
    const remoteText = locatedRemote.filter(item => item.kind === 'text' && samePath(item.path, path))
    if (!remoteText.length) continue
    if ([...transformed, ...locatedRemote].some(item => item.kind !== 'text' && item.kind !== 'move' && (prefix(item.path, path) || prefix(path, item.path)))) fail('同一事务含相交的文本和结构修改，需要明确合并。')
    const localText = transformed.filter(item => item.kind === 'text' && samePath(sourcePath(item.path), path)).map(item => ({ ...item, path }))
    const opaque = opaqueSyncString(path)
    if (opaque && !syncEquivalent(localText, remoteText)) fail('并发绘图或附件属性需要明确合并。')
    const replacement = opaque ? [] : transformSyncTextMutations(localText, remoteText, later(localIdentity, remoteIdentity))
    if (!replacement) fail('同步文字事务不能按共同源版本组合。')
    let inserted = false
    transformed = transformed.flatMap(item => {
      if (item.kind !== 'text' || !samePath(sourcePath(item.path), path)) return [item]
      if (inserted) return []
      inserted = true; return replacement.map(item => ({ ...item, path: outputPath }))
    })
  }
  for (const other of locatedRemote) {
    if (other.kind === 'move') continue
    const next: SyncMutation[] = []
    for (const mutation of transformed) {
      const createdReviews = mergeCreatedDocumentRevisionCollection(mutation, other, later(localIdentity, remoteIdentity), syncEquivalent)
      if (createdReviews) { next.push(...createdReviews); continue }
      const structure = transformSyncStructure(mutation, other, later(localIdentity, remoteIdentity))
      if (structure) { next.push(...structure); continue }
      const a = mutation.path, b = other.path
      if (overlappingDrawingEdits(a, b) || samePath(a, b) && opaqueSyncString(a)) {
        if (syncEquivalent(mutation, other)) continue
        fail('并发绘图或附件属性需要明确合并。')
      }
      if (!prefix(a, b) && !prefix(b, a)) { next.push(mutation); continue }
      if (mutation.kind === 'text' && other.kind === 'text' && samePath(sourcePath(a), b)) { next.push(mutation); continue }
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
      if (samePath(a, b) && mutation.kind === 'set' && other.kind === 'set') {
        if (later(localIdentity, remoteIdentity)) next.push(mutation)
        continue
      }
      if (mutation.kind === 'remove' && prefix(a, b)) { next.push(mutation); continue }
      fail('并发结构或同一属性修改需要明确合并，未确认内容已保留。')
    }
    transformed = next
  }
  return transformed
}
/** Used by the same local history entry after remote updates. It never rewinds
 * a server revision or substitutes an earlier whole-document snapshot. */
export function mergeSyncHistory(base: SyncRecord, target: SyncRecord, current: SyncRecord, transactionId: string): SyncRecord {
  const original = diffSyncModels(base, target)
  const mutations = rebaseLiteralSheetCells(base, current, original, syncEquivalent)
    ?? rebaseSyncMutations(original, diffSyncModels(base, current), { clientId: 'local-history', transactionId }, { clientId: 'current-author', transactionId: 'confirmed-and-local' })
  return applySyncMutations(current, mutations)
}
