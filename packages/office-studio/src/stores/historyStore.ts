import { defineStore } from 'pinia'
import { computed, markRaw, reactive, ref } from 'vue'
import type { HistorySavepoint, HistorySnapshotPublication, UnitHistory } from '../platform/history/history-types.ts'

export type { HistoryEntry, HistorySavepoint, UnitHistory } from '../platform/history/history-types.ts'
export interface HistorySettledEvent { unitId: string; action: 'execute' | 'amend' | 'undo' | 'redo' | 'derived' | 'clear' }
export interface HistoryContentAdapter {
  capture(): unknown
  validate?(before: unknown, after: unknown): void
  restore(base: unknown, target: unknown, entryRevision: number): void
}
export const useHistoryStore = defineStore('content-history', () => {
  const units = reactive<Record<string, UnitHistory>>(Object.create(null) as Record<string, UnitHistory>)
  const activeUnit = ref('')
  const applyingDepth = ref(0)
  const applyingUnits = new Set<string>()
  const observers = new Set<{ changed(event: HistorySettledEvent): void; failed(error: unknown): void }>()
  const contentAdapters = new Map<string, HistoryContentAdapter>()
  const writeGuards = new Map<string, Set<() => void>>()
  const adaptedEntries = new WeakMap<object, { before: unknown; after: unknown; adapter: HistoryContentAdapter }>()
  let revisionCounter = 0
  let generationCounter = 0
  const current = computed(() => units[activeUnit.value])
  const canUndo = computed(() => Boolean(current.value?.undo.length))
  const canRedo = computed(() => Boolean(current.value?.redo.length))
  const isApplying = computed(() => applyingDepth.value > 0)
  function unit(id: string): UnitHistory {
    return units[id] ??= { undo: [], redo: [], revision: ++revisionCounter, savedRevision: revisionCounter, generation: ++generationCounter }
  }
  function activate(id: string): void { unit(id); activeUnit.value = id }
  function begin(id: string): void {
    if (applyingUnits.has(id)) throw new Error('当前文档的历史事务正在提交，请在提交完成后编辑。')
    applyingUnits.add(id)
    applyingDepth.value++
  }
  function settled(id: string, action: HistorySettledEvent['action']): void {
    for (const observer of [...observers]) {
      try { observer.changed({ unitId: id, action }) } catch (error) { observer.failed(error) }
    }
  }
  function end(id: string, action: HistorySettledEvent['action']): void {
    applyingUnits.delete(id)
    applyingDepth.value--
    settled(id, action)
  }
  function execute(id: string, label: string, redo: () => void, undo: () => void): HistorySavepoint {
    for (const guard of writeGuards.get(id) ?? []) guard()
    const target = unit(id)
    const adapter = contentAdapters.get(id), before = adapter?.capture()
    begin(id)
    try {
      redo()
      const after = ++revisionCounter
      const entry = markRaw({ label, undo, redo, before: target.revision, after })
      if (adapter) {
        try { const content = adapter.capture(); adapter.validate?.(before, content); adaptedEntries.set(entry, { before, after: content, adapter }) }
        catch (error) { undo(); throw error }
      }
      target.undo.push(entry)
      if (target.undo.length > 100) target.undo.shift()
      target.redo = []
      target.revision = after
      return { unitId: id, revision: after, generation: target.generation }
    } finally { end(id, 'execute') }
  }
  /** Publish derived document caches under the same reentrancy guard without
   * changing the content revision, dirty state, savepoint or redo branch.
   */
  function publishDerived(id: string, publish: () => void): void {
    unit(id)
    begin(id)
    try { publish() } finally { end(id, 'derived') }
  }
  /** Prepare adapter-owned derived caches before the live publication. Neither
   * content revisions nor the adapter's author validation are changed. */
  function prepareDerivedCacheRebase(id: string, refresh: (snapshot: unknown, revision: number) => unknown): HistorySnapshotPublication {
    const target = units[id]
    const prepared: Array<{ entry: object; source: NonNullable<ReturnType<typeof adaptedEntries.get>>;
      before: unknown; after: unknown; originalBefore: unknown; originalAfter: unknown }> = []
    for (const entry of [...(target?.undo ?? []), ...(target?.redo ?? [])]) {
      const source = adaptedEntries.get(entry)
      if (source) prepared.push({ entry, source, originalBefore: source.before, originalAfter: source.after,
        before: refresh(source.before, entry.before), after: refresh(source.after, entry.after) })
    }
    let committed = false
    return { commit: () => {
      if (units[id] !== target) throw new Error('派生缓存对应的内容历史宿主已更换。')
      for (const value of prepared) if (adaptedEntries.get(value.entry) !== value.source
        || value.source.before !== value.originalBefore || value.source.after !== value.originalAfter) throw new Error('派生缓存准备期间历史快照已更换。')
      for (const { source, before, after } of prepared) { source.before = before; source.after = after }
      committed = true
    }, rollback: () => {
      if (!committed) return
      for (const { source, originalBefore, originalAfter } of prepared) { source.before = originalBefore; source.after = originalAfter }
      committed = false
    } }
  }
  /** Only the exact, applied top entry can be changed by a recent-paste option. */
  function canAmend(id: string, savepoint: HistorySavepoint): boolean {
    const target = units[id], entry = target?.undo.at(-1)
    return Boolean(target && entry && !applyingUnits.has(id) && !target.redo.length
      && savepoint?.unitId === id && Number.isSafeInteger(savepoint.revision) && savepoint.revision > 0
      && Number.isSafeInteger(savepoint.generation) && savepoint.generation === target.generation
      && savepoint.revision === target.revision && entry.after === target.revision)
  }
  /** Replace the redo and after revision atomically, retaining the original undo and before revision. */
  function amendWithReceipt(id: string, savepoint: HistorySavepoint, label: string, redo: () => void,
    snapshots?: HistorySnapshotPublication): HistorySavepoint | undefined {
    for (const guard of writeGuards.get(id) ?? []) guard()
    if (!canAmend(id, savepoint)) return undefined
    const target = units[id]!, index = target.undo.length - 1, entry = target.undo[index]!
    const adapted = adaptedEntries.get(entry)
    const previous = adapted?.adapter.capture()
    begin(id)
    try {
      redo()
      const after = ++revisionCounter
      const replacement = markRaw({ ...entry, label, redo, after })
      if (adapted) {
        try { const content = adapted.adapter.capture(); adapted.adapter.validate?.(previous, content); adaptedEntries.set(replacement, { ...adapted, after: content }) }
        catch (error) { snapshots?.rollback(); adapted.adapter.restore(adapted.adapter.capture(), previous, entry.after); throw error }
      }
      snapshots?.commit()
      target.undo[index] = replacement
      target.revision = after
      return { unitId: id, revision: after, generation: target.generation }
    } catch (error) { snapshots?.rollback(); throw error }
    finally { end(id, 'amend') }
  }
  function amend(id: string, savepoint: HistorySavepoint, label: string, redo: () => void): boolean {
    return amendWithReceipt(id, savepoint, label, redo) !== undefined
  }
  function undo(): string | undefined {
    const id = activeUnit.value
    for (const guard of writeGuards.get(id) ?? []) guard()
    const target = current.value
    const entry = target?.undo.at(-1)
    if (!target || !entry) return
    begin(id)
    try {
      const adapted = adaptedEntries.get(entry), adapter = contentAdapters.get(id)
      if (adapted && adapter === adapted.adapter) adapter.restore(adapted.after, adapted.before, entry.after)
      else entry.undo()
      target.undo.pop()
      target.redo.push(entry)
      target.revision = entry.before
    } finally { end(id, 'undo') }
    return entry.label
  }
  function redo(): string | undefined {
    const id = activeUnit.value
    for (const guard of writeGuards.get(id) ?? []) guard()
    const target = current.value
    const entry = target?.redo.at(-1)
    if (!target || !entry) return
    begin(id)
    try {
      const adapted = adaptedEntries.get(entry), adapter = contentAdapters.get(id)
      if (adapted && adapter === adapted.adapter) adapter.restore(adapted.before, adapted.after, entry.after)
      else entry.redo()
      target.redo.pop()
      target.undo.push(entry)
      target.revision = entry.after
    } finally { end(id, 'redo') }
    return entry.label
  }
  function clear(id: string): void {
    if (applyingUnits.has(id)) throw new Error('当前文档的历史事务正在提交，请在提交完成后编辑。')
    delete units[id]
    unit(id)
    settled(id, 'clear')
  }
  function captureSavepoint(id: string): HistorySavepoint {
    const target = unit(id)
    return { unitId: id, revision: target.revision, generation: target.generation }
  }
  /** A completed asynchronous save acknowledges its input revision, never later edits. */
  function markSaved(id: string, savepoint?: HistorySavepoint): boolean {
    const target = savepoint ? units[id] : unit(id)
    if (!target || (savepoint && (savepoint.unitId !== id || savepoint.generation !== target.generation
      || !Number.isSafeInteger(savepoint.revision) || savepoint.revision <= 0 || savepoint.revision > revisionCounter))) return false
    target.savedRevision = savepoint?.revision ?? target.revision
    return true
  }
  function isDirty(id: string): boolean { const target = units[id]; return Boolean(target && target.revision !== target.savedRevision) }
  function onSettled(changed: (event: HistorySettledEvent) => void, failed: (error: unknown) => void): () => void {
    const observer = { changed, failed }; observers.add(observer); return () => { observers.delete(observer) }
  }
  function bindContentAdapter(id: string, adapter: HistoryContentAdapter): () => void {
    if (contentAdapters.has(id)) throw new Error('文档已经绑定同步历史适配器。')
    if (applyingUnits.has(id)) throw new Error('内容历史正在发布。')
    const target = unit(id)
    if (target.undo.length || target.redo.length) throw new Error('接入协作前请保留或清理既有本地历史，不能覆盖未适配的历史。')
    contentAdapters.set(id, adapter)
    return () => {
      if (contentAdapters.get(id) !== adapter) return
      contentAdapters.delete(id)
      // Once remote authors have been merged, old whole-model callbacks must
      // never become the fallback for these collaboration entries.
      for (const list of [units[id]?.undo, units[id]?.redo]) if (list) {
        for (let index = list.length - 1; index >= 0; index--) if (adaptedEntries.get(list[index]!)?.adapter === adapter) list.splice(index, 1)
      }
    }
  }
  function registerWriteGuard(id: string, guard: () => void): () => void {
    const guards = writeGuards.get(id) ?? new Set<() => void>(); guards.add(guard); writeGuards.set(id, guards)
    return () => { guards.delete(guard); if (!guards.size && writeGuards.get(id) === guards) writeGuards.delete(id) }
  }
  return { units, activeUnit, applyingDepth, canUndo, canRedo, isApplying, activate, execute, publishDerived, prepareDerivedCacheRebase, canAmend, amend, amendWithReceipt, undo, redo, clear, captureSavepoint, markSaved, isDirty, onSettled, bindContentAdapter, registerWriteGuard }
})
