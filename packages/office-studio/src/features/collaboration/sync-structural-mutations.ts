import { OfficeServerError, type SyncMutation, type SyncPath, type SyncValue } from './office-server-protocol'

export const syncPathPrefix = (a: SyncPath, b: SyncPath): boolean => a.length <= b.length
  && a.every((part, index) => part.kind === b[index]?.kind && part.value === b[index]?.value)
export const syncSamePath = (a: SyncPath, b: SyncPath): boolean => a.length === b.length && syncPathPrefix(a, b)
export function syncAuthorId(value: SyncValue): string | undefined {
  return value && typeof value === 'object' && !Array.isArray(value) && typeof value.id === 'string' ? value.id : undefined
}
export function syncMoveSource(mutation: Extract<SyncMutation, { kind: 'move' }>): SyncPath {
  return [...(mutation.fromPath ?? mutation.path), { kind: 'id', value: mutation.id }]
}
export function syncMoveTarget(mutation: Extract<SyncMutation, { kind: 'move' }>): SyncPath {
  return [...mutation.path, { kind: 'id', value: mutation.id }]
}
export function relocateSyncPath(path: SyncPath, move: Extract<SyncMutation, { kind: 'move' }>): SyncPath {
  const source = syncMoveSource(move)
  return syncPathPrefix(source, path) ? [...syncMoveTarget(move), ...path.slice(source.length)] : path
}
export function originalSyncPath(path: SyncPath, moves: readonly Extract<SyncMutation, { kind: 'move' }>[]): SyncPath {
  let result = path
  for (let index = moves.length - 1; index >= 0; index--) {
    const movement = moves[index]!, target = syncMoveTarget(movement)
    if (syncPathPrefix(target, result)) result = [...syncMoveSource(movement), ...result.slice(target.length)]
  }
  return result
}
/** Rebase locations in transaction order. A losing first move must also change
 * the locations used by later moves and edits of that same author. */
export function transformSyncMoveSequence(incoming: readonly SyncMutation[], remote: Extract<SyncMutation, { kind: 'move' }>, localLater: boolean): SyncMutation[] {
  let current: Extract<SyncMutation, { kind: 'move' }> | undefined = remote
  const result: SyncMutation[] = []
  for (const mutation of incoming) {
    if (!current) { result.push(mutation); continue }
    const samePlacement: boolean = mutation.kind === 'move' && syncSamePath(syncMoveSource(mutation), syncMoveSource(current))
      && syncSamePath(mutation.path, current.path) && (mutation.beforeId ?? null) === (current.beforeId ?? null)
    const changes = transformSyncStructure(mutation, current, localLater) ?? [mutation]
    const reverse: SyncMutation[] = samePlacement ? [] : transformSyncStructure(current, mutation, !localLater) ?? [current]
    result.push(...changes)
    current = reverse.find((item): item is Extract<SyncMutation, { kind: 'move' }> => item.kind === 'move')
  }
  return result
}

export function readSyncValue(model: SyncValue, path: SyncPath): SyncValue | undefined {
  let value: SyncValue | undefined = model
  for (const part of path) {
    if (part.kind === 'key') value = value && typeof value === 'object' && !Array.isArray(value) ? value[part.value] : undefined
    else if (Array.isArray(value)) {
      if (part.kind === 'index') value = value[part.value]
      else { const matches = value.filter(item => syncAuthorId(item) === part.value); value = matches.length === 1 ? matches[0] : undefined }
    } else return undefined
    if (value === undefined) return undefined
  }
  return value
}
function conflict(message: string): never { throw new OfficeServerError('REVISION_CONFLICT', message, 409) }

/** Collection order and author location are separate from the author's fields.
 * Successor hints come from the applied source model, never from array indices. */
export function transformSyncStructure(mutation: SyncMutation, remote: SyncMutation, localLater: boolean): SyncMutation[] | undefined {
  if (remote.kind === 'insert' && mutation.kind === 'move' && syncSamePath(mutation.path, remote.path)) {
    const id = syncAuthorId(remote.value)
    return [{ ...mutation, ...((mutation.beforeId ?? null) === (remote.beforeId ?? null) && !localLater && id ? { beforeId: id } : {}) }]
  }
  if (remote.kind === 'move') {
    const source = syncMoveSource(remote), target = syncMoveTarget(remote), origin = remote.fromPath ?? remote.path
    if (mutation.kind === 'move' && syncSamePath(syncMoveSource(mutation), source)) {
      if (!localLater) return []
      return [{ ...mutation, fromPath: remote.path }]
    }
    if (syncPathPrefix(mutation.path, source) && mutation.kind === 'set') {
      conflict('并发替换包含已移动的作者，请在当前版本中合并。')
    }
    if (mutation.kind === 'remove' && syncPathPrefix(mutation.path, source) && !syncPathPrefix(mutation.path, target)) {
      return [{ kind: 'remove', path: target }, mutation]
    }
    let result: SyncMutation = { ...mutation, path: relocateSyncPath(mutation.path, remote) }
    if (result.kind === 'move') result = { ...result, fromPath: relocateSyncPath(result.fromPath ?? mutation.path, remote) }
    if ((result.kind === 'insert' || result.kind === 'move') && syncSamePath(result.path, origin) && result.beforeId === remote.id) {
      const beforeId = remote.nextId ?? null
      if (result.kind === 'move' && beforeId === result.id) return []
      result = { ...result, beforeId }
    }
    if ((result.kind === 'insert' || result.kind === 'move') && syncSamePath(result.path, remote.path)
      && (result.beforeId ?? null) === (remote.beforeId ?? null) && !localLater) {
      const id = result.kind === 'move' ? result.id : syncAuthorId(result.value)
      if (id !== remote.id) result = { ...result, beforeId: remote.id }
    }
    return [result]
  }
  if (mutation.kind === 'move' && remote.kind !== 'remove') {
    const source = syncMoveSource(mutation)
    if (remote.kind === 'set' && (syncPathPrefix(remote.path, source) || syncPathPrefix(remote.path, mutation.path))
      && !(syncSamePath(remote.path, source) && syncAuthorId(remote.value) === mutation.id)) {
      conflict('并发替换改变了移动的源或目标集合，请在当前版本中合并。')
    }
    return [mutation]
  }
  if (remote.kind !== 'remove') return undefined
  if (syncPathPrefix(remote.path, mutation.path)
    || mutation.kind === 'move' && syncPathPrefix(remote.path, syncMoveSource(mutation))) {
    const [root, sheet, collection, thread] = mutation.path
    if (mutation.kind !== 'remove' && root?.kind === 'key' && root.value === 'sheets' && sheet?.kind === 'id'
      && collection?.kind === 'key' && collection.value === 'cellThreads' && thread?.kind === 'id') {
      conflict('The worksheet discussion was deleted before the edit could be saved.')
    }
    return []
  }
  if (mutation.kind === 'remove' && syncPathPrefix(mutation.path, remote.path)) return [mutation]
  const removed = remote.path.at(-1)
  if (removed?.kind !== 'id') return undefined
  const parent = remote.path.slice(0, -1)
  if ((mutation.kind === 'insert' || mutation.kind === 'move') && syncSamePath(mutation.path, parent)) {
    const beforeId = mutation.beforeId === removed.value ? remote.nextId ?? null : mutation.beforeId
    if (mutation.kind === 'move' && beforeId === mutation.id) conflict('已删除的相邻作者形成自引用移动，请在当前版本中合并。')
    return [{ ...mutation, beforeId }]
  }
  if (mutation.kind === 'remove' && syncSamePath(mutation.path.slice(0, -1), parent) && mutation.nextId === removed.value) {
    return [{ ...mutation, nextId: remote.nextId ?? null }]
  }
  return undefined
}
