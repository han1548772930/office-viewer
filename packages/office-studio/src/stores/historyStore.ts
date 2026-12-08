import { defineStore, type Pinia } from 'pinia'
import { computed, markRaw, onScopeDispose, reactive, ref, toRef } from 'vue'
import type { HistoryEntry, HistorySavepoint, HistorySnapshotPublication, LinkedHistoryChange, UnitHistory } from '../platform/history/history-types.ts'
import { planLinkedHistoryRetirement } from '../platform/history/linked-history-retirement.ts'

export type { HistoryEntry, HistorySavepoint, LinkedHistoryChange, UnitHistory } from '../platform/history/history-types.ts'
export interface HistorySettledEvent { unitId: string; action: 'execute' | 'amend' | 'undo' | 'redo' | 'derived' | 'boundary' | 'clear' | 'retire' }
export interface HistoryContentAdapter {
  capture(): unknown
  validate?(before: unknown, after: unknown): void
  restore(base: unknown, target: unknown, entryRevision: number): void
  /** Multi-document replay prepares all merged candidates before publication. */
  prepareRestore?(base: unknown, target: unknown, entryRevision: number): HistorySnapshotPublication
  /** Shared owner stages one durable queue entry for a multi-unit edit. */
  linked?: { prepare(unitIds: readonly string[], label: string): HistorySnapshotPublication }
}
/** All model callbacks, revisions, adapters and write guards stay with one owner.
 * A workbench context only chooses the unit whose stack its UI displays. */
export interface ContentHistoryAuthority {
  units: Record<string, UnitHistory>
  applyingDepth: number
  isApplying: boolean
  execute(id: string, label: string, redo: () => void, undo: () => void): HistorySavepoint
  executeLinked(label: string, changes: readonly LinkedHistoryChange[]): HistorySavepoint[]
  publishDerived(id: string, publish: () => void): void
  publishBoundary(id: string, publish: () => void): void
  prepareDerivedCacheRebase(id: string, refresh: (snapshot: unknown, revision: number) => unknown): HistorySnapshotPublication
  canAmend(id: string, savepoint: HistorySavepoint): boolean
  amend(id: string, savepoint: HistorySavepoint, label: string, redo: () => void): boolean
  amendWithReceipt(id: string, savepoint: HistorySavepoint, label: string, redo: () => void, snapshots?: HistorySnapshotPublication): HistorySavepoint | undefined
  undo(id?: string): string | undefined
  redo(id?: string): string | undefined
  clear(id: string): void
  /** Drop replayable entries while preserving the open unit's lifetime/savepoint. */
  discardEntries(id: string): void
  captureSavepoint(id: string): HistorySavepoint
  markSaved(id: string, savepoint?: HistorySavepoint): boolean
  isDirty(id: string): boolean
  onSettled(changed: (event: HistorySettledEvent) => void, failed: (error: unknown) => void): () => void
  bindContentAdapter(id: string, adapter: HistoryContentAdapter): () => void
  registerWriteGuard(id: string, guard: () => void): () => void
}
export function bindContentHistoryAuthority(pinia: Pinia, authority: ContentHistoryAuthority, assertWrite?: () => void, readOnly?: () => boolean): () => void {
  if (pinia.state.value['content-history'] !== undefined) throw new Error('创建工作台之前必须绑定内容历史权威。')
  // Register this context's store explicitly. Nested editor stores resolve the
  // same ID in this Pinia, without consulting a global active instance.
  const context = defineStore('content-history', () => scopedHistory(authority, assertWrite, readOnly))(pinia)
  return () => context.$dispose()
}
function scopedHistory(authority: ContentHistoryAuthority, assertWrite?: () => void, readOnly?: () => boolean) {
  const activeUnit = ref('')
  const current = computed(() => authority.units[activeUnit.value])
  return {
    units: authority.units, activeUnit, applyingDepth: toRef(authority, 'applyingDepth'),
    isApplying: computed(() => authority.isApplying),
    canUndo: computed(() => !readOnly?.() && Boolean(current.value?.undo.length)),
    canRedo: computed(() => !readOnly?.() && Boolean(current.value?.redo.length)),
    activate: (id: string) => { authority.captureSavepoint(id); activeUnit.value = id },
    execute: (...args: Parameters<ContentHistoryAuthority['execute']>) => { assertWrite?.(); return authority.execute(...args) }, publishDerived: authority.publishDerived,
    executeLinked: (...args: Parameters<ContentHistoryAuthority['executeLinked']>) => { assertWrite?.(); return authority.executeLinked(...args) },
    publishBoundary: (...args: Parameters<ContentHistoryAuthority['publishBoundary']>) => { assertWrite?.(); authority.publishBoundary(...args) },
    prepareDerivedCacheRebase: authority.prepareDerivedCacheRebase,
    canAmend: authority.canAmend,
    amend: (...args: Parameters<ContentHistoryAuthority['amend']>) => { assertWrite?.(); return authority.amend(...args) },
    amendWithReceipt: (...args: Parameters<ContentHistoryAuthority['amendWithReceipt']>) => { assertWrite?.(); return authority.amendWithReceipt(...args) },
    undo: (id = activeUnit.value) => { assertWrite?.(); return authority.undo(id) }, redo: (id = activeUnit.value) => { assertWrite?.(); return authority.redo(id) },
    clear: (id: string) => { assertWrite?.(); authority.clear(id) }, captureSavepoint: authority.captureSavepoint, markSaved: authority.markSaved,
    discardEntries: (id: string) => { assertWrite?.(); authority.discardEntries(id) },
    isDirty: authority.isDirty, onSettled: authority.onSettled,
    bindContentAdapter: authority.bindContentAdapter, registerWriteGuard: authority.registerWriteGuard,
  }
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
  type LinkedMember = { id: string; target: UnitHistory; generation: number; entry: HistoryEntry; change: LinkedHistoryChange }
  const linkedEntries = new WeakMap<object, readonly LinkedMember[]>()
  onScopeDispose(() => {
    // Dispose only this authority's stacks. Scoped workbench histories above
    // share them and must leave them intact when a single view closes.
    observers.clear(); contentAdapters.clear(); writeGuards.clear()
    for (const [id, target] of Object.entries(units)) {
      for (const entry of [...target.undo, ...target.redo]) {
        adaptedEntries.delete(entry); linkedEntries.delete(entry)
      }
      target.undo.length = target.redo.length = 0
      delete units[id]
    }
    activeUnit.value = ''
  })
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
  function beginLinked(ids: readonly string[]): void {
    if (ids.some(id => applyingUnits.has(id))) throw new Error('关联文档的历史事务正在提交，请在提交完成后编辑。')
    for (const id of ids) applyingUnits.add(id)
    // One transition; synchronous observers cannot enter another participant
    // between acquiring its model lock and acquiring the next lock.
    applyingDepth.value++
  }
  function endLinked(ids: readonly string[], action: HistorySettledEvent['action']): void {
    for (const id of ids) applyingUnits.delete(id)
    applyingDepth.value--
    for (const id of ids) settled(id, action)
  }
  function retirement(discarded: readonly HistoryEntry[]) {
    const plan = planLinkedHistoryRetirement(discarded, entry => linkedEntries.get(entry), id => units[id])
    const stacks = plan.ownerIds.flatMap(id => units[id] ? linkedStackSnapshots([units[id]!]) : [])
    const associations = [...plan.entries].map(entry => ({ entry, linked: linkedEntries.get(entry), adapted: adaptedEntries.get(entry) }))
    return { ...plan, commit() {
      plan.commit()
      for (const entry of plan.entries) { linkedEntries.delete(entry); adaptedEntries.delete(entry) }
    }, rollback() {
      // A synchronous observer may throw after a stack write. Restore the
      // cascade, including third-party owners and its replay associations.
      for (const saved of associations) {
        if (saved.linked) linkedEntries.set(saved.entry, saved.linked)
        if (saved.adapted) adaptedEntries.set(saved.entry, saved.adapted)
      }
      restoreLinkedStacks(stacks)
    } }
  }
  function branchDiscarded(target: UnitHistory): HistoryEntry[] {
    return [...target.redo, ...(target.undo.length >= 100 ? target.undo.slice(0, target.undo.length - 99) : [])]
  }
  function endRetirement(ids: readonly string[], primary: readonly string[], action: HistorySettledEvent['action'], committed: boolean): void {
    for (const id of ids) applyingUnits.delete(id)
    applyingDepth.value--
    if (committed) for (const id of ids) settled(id, primary.includes(id) ? action : 'retire')
  }
  function rollbackLinked(publications: readonly HistorySnapshotPublication[], error: unknown): never {
    const errors: unknown[] = [error]
    for (let index = publications.length - 1; index >= 0; index--) {
      try { publications[index]!.rollback() } catch (failure) { errors.push(failure) }
    }
    if (errors.length > 1) throw new AggregateError(errors, '关联文档事务失败，回滚时也发生错误。')
    throw error
  }
  function preparedLinked(publication: HistorySnapshotPublication): HistorySnapshotPublication {
    if (!publication || typeof publication.commit !== 'function' || typeof publication.rollback !== 'function'
      || publication.check !== undefined && typeof publication.check !== 'function') throw new TypeError('关联历史必须同步返回可提交、可回滚的候选。')
    return publication
  }
  function linkedStackSnapshots(targets: readonly UnitHistory[]) {
    return targets.map(target => ({ target, undo: [...target.undo], redo: [...target.redo], revision: target.revision }))
  }
  function restoreLinkedStacks(snapshots: ReturnType<typeof linkedStackSnapshots>): void {
    for (const saved of snapshots) {
      saved.target.undo = saved.undo; saved.target.redo = saved.redo; saved.target.revision = saved.revision
    }
  }
  function assertLinkedMembers(members: readonly LinkedMember[], direction: 'undo' | 'redo'): void {
    for (const member of members) {
      if (units[member.id] !== member.target || member.target.generation !== member.generation
        || member.target[direction].at(-1) !== member.entry) {
        throw new Error('关联文档已关闭、重新打开或有后续编辑，请先恢复关联文档的历史位置。')
      }
      const adapted = adaptedEntries.get(member.entry)
      if (adapted && contentAdapters.get(member.id) !== adapted.adapter) throw new Error('关联文档的协作历史所有者已更改。')
    }
  }
  function prepareLinkedAdapter(ids: readonly string[], label: string): HistorySnapshotPublication | undefined {
    const adapters = ids.map(id => contentAdapters.get(id)), owner = adapters.find(adapter => adapter?.linked)?.linked
    if (!owner) return
    if (adapters.some(adapter => adapter?.linked !== owner)) throw new Error('关联文档需要连接同一个联合同步所有者后才能共同提交。')
    return preparedLinked(owner.prepare(ids, label))
  }
  /** Each document retains its own stack. One linked step advances all of its
   * participants together; later unrelated edits must be undone first. */
  function executeLinked(label: string, changes: readonly LinkedHistoryChange[]): HistorySavepoint[] {
    if (!Array.isArray(changes) || changes.length < 2 || changes.length > 100
      || changes.some(change => !change || typeof change.unitId !== 'string' || !change.unitId.trim() || typeof change.prepare !== 'function'
        || change.callbacks !== undefined && (typeof change.callbacks?.undo !== 'function' || typeof change.callbacks?.redo !== 'function'))
      || new Set(changes.map(change => change.unitId)).size !== changes.length) throw new TypeError('关联历史需要 2 至 100 个不同的内容单元。')
    const captured = changes.map(change => ({ ...change, callbacks: change.callbacks && { ...change.callbacks } })), ids = captured.map(change => change.unitId)
    const retired = retirement(ids.flatMap(id => branchDiscarded(unit(id))))
    const lockedIds = [...new Set([...ids, ...retired.ownerIds])]
    beginLinked(lockedIds)
    let committed = false
    try {
      for (const id of ids) for (const guard of writeGuards.get(id) ?? []) guard()
      const owners = captured.map(change => {
        const adapter = contentAdapters.get(change.unitId)
        if (adapter && !adapter.prepareRestore) throw new Error('协作适配器尚未提供关联文档的候选恢复接口。')
        return { change, target: unit(change.unitId), adapter, before: adapter?.capture() }
      })
      const prepared: HistorySnapshotPublication[] = [], stacks = linkedStackSnapshots(owners.map(owner => owner.target))
      try {
        const synchronization = prepareLinkedAdapter(ids, label)
        for (const owner of owners) prepared.push(preparedLinked(owner.change.prepare('initial')))
        for (const id of ids) for (const guard of writeGuards.get(id) ?? []) guard()
        for (const publication of prepared) publication.check?.()
        for (const publication of prepared) publication.commit()
        const contents = owners.map(owner => owner.adapter?.capture())
        for (let index = 0; index < owners.length; index++) {
          const owner = owners[index]!
          if (contentAdapters.get(owner.change.unitId) !== owner.adapter) throw new Error('关联文档的协作适配器在提交期间已更改。')
          owner.adapter?.validate?.(owner.before, contents[index])
        }
        if (synchronization) { prepared.push(synchronization); synchronization.check?.(); synchronization.commit() }
        const members: LinkedMember[] = owners.map((owner, index) => {
          const entry = markRaw({ label, before: owner.target.revision, after: ++revisionCounter,
            undo: owner.change.callbacks?.undo ?? (() => replayLinked(owner.change.unitId, 'undo')),
            redo: owner.change.callbacks?.redo ?? (() => replayLinked(owner.change.unitId, 'redo')) })
          if (owner.adapter) adaptedEntries.set(entry, { before: owner.before, after: contents[index], adapter: owner.adapter })
          return { id: owner.change.unitId, target: owner.target, generation: owner.target.generation, entry, change: owner.change }
        })
        prepared.push(retired); retired.commit()
        for (const member of members) {
          linkedEntries.set(member.entry, members)
          member.target.undo.push(member.entry)
          if (member.target.undo.length > 100) member.target.undo.shift()
          member.target.redo = []
          member.target.revision = member.entry.after
        }
        committed = true
        return members.map(member => ({ unitId: member.id, revision: member.entry.after, generation: member.generation }))
      } catch (error) { restoreLinkedStacks(stacks); rollbackLinked(prepared, error) }
    } finally {
      // Failed publication has no content/history settlement notification.
      endRetirement(lockedIds, ids, 'execute', committed)
    }
  }
  function replayLinked(id: string, direction: 'undo' | 'redo'): string | undefined {
    const entry = units[id]?.[direction].at(-1), members = entry && linkedEntries.get(entry)
    if (!entry || !members) return
    const ids = members.map(member => member.id)
    beginLinked(ids)
    let committed = false
    try {
      assertLinkedMembers(members, direction)
      for (const owner of ids) for (const guard of writeGuards.get(owner) ?? []) guard()
      assertLinkedMembers(members, direction)
      const prepared: HistorySnapshotPublication[] = [], stacks = linkedStackSnapshots(members.map(member => member.target))
      try {
        const synchronization = prepareLinkedAdapter(ids, (direction === 'undo' ? '撤销：' : '重做：') + entry.label)
        for (const member of members) {
          const adapted = adaptedEntries.get(member.entry)
          if (adapted) {
            if (!adapted.adapter.prepareRestore) throw new Error('协作适配器尚未提供关联文档的候选恢复接口。')
            prepared.push(preparedLinked(adapted.adapter.prepareRestore(direction === 'undo' ? adapted.after : adapted.before,
              direction === 'undo' ? adapted.before : adapted.after, member.entry.after)))
          } else prepared.push(preparedLinked(member.change.prepare(direction)))
        }
        assertLinkedMembers(members, direction)
        for (const owner of ids) for (const guard of writeGuards.get(owner) ?? []) guard()
        for (const publication of prepared) publication.check?.()
        const adaptedBefore = members.map(member => adaptedEntries.get(member.entry)?.adapter.capture())
        for (const publication of prepared) publication.commit()
        for (let index = 0; index < members.length; index++) {
          const adapted = adaptedEntries.get(members[index]!.entry)
          if (adapted) adapted.adapter.validate?.(adaptedBefore[index], adapted.adapter.capture())
        }
        if (synchronization) { prepared.push(synchronization); synchronization.check?.(); synchronization.commit() }
        for (const member of members) {
          member.target[direction].pop()
          member.target[direction === 'undo' ? 'redo' : 'undo'].push(member.entry)
          member.target.revision = direction === 'undo' ? member.entry.before : member.entry.after
        }
        committed = true
      } catch (error) { restoreLinkedStacks(stacks); rollbackLinked(prepared, error) }
    } finally {
      if (committed) endLinked(ids, direction)
      else { for (const owner of ids) applyingUnits.delete(owner); applyingDepth.value-- }
    }
    return entry.label
  }
  function execute(id: string, label: string, redo: () => void, undo: () => void): HistorySavepoint {
    for (const guard of writeGuards.get(id) ?? []) guard()
    const target = unit(id)
    const retired = retirement(branchDiscarded(target)), ids = [...new Set([id, ...retired.ownerIds])]
    beginLinked(ids)
    let committed = false
    try {
      const adapter = contentAdapters.get(id), before = adapter?.capture()
      redo()
      const after = ++revisionCounter
      const entry = markRaw({ label, undo, redo, before: target.revision, after })
      if (adapter) {
        try { const content = adapter.capture(); adapter.validate?.(before, content); adaptedEntries.set(entry, { before, after: content, adapter }) }
        catch (error) { undo(); throw error }
      }
      retired.commit()
      target.undo.push(entry)
      if (target.undo.length > 100) target.undo.shift()
      target.redo = []
      target.revision = after
      committed = true
      return { unitId: id, revision: after, generation: target.generation }
    } finally { endRetirement(ids, [id], 'execute', committed) }
  }
  /** Publish derived document caches under the same reentrancy guard without
   * changing the content revision, dirty state, savepoint or redo branch.
   */
  function publishDerived(id: string, publish: () => void): void {
    unit(id)
    begin(id)
    try { publish() } finally { end(id, 'derived') }
  }
  /** Persist a change that requires explicit authorization in either direction.
   * Neither Ctrl+Z nor a redo branch may replay the previous credentials. */
  function publishBoundary(id: string, publish: () => void): void {
    for (const guard of writeGuards.get(id) ?? []) guard()
    if (contentAdapters.has(id)) throw new Error('无法在连接协作期间更改原生文档保护。请先断开协作。')
    const target = unit(id)
    const retired = retirement([...target.undo, ...target.redo]), ids = [...new Set([id, ...retired.ownerIds])]
    beginLinked(ids)
    let committed = false
    try {
      publish()
      retired.commit()
      target.undo = []
      target.redo = []
      target.revision = ++revisionCounter
      target.generation = ++generationCounter
      committed = true
    } finally { endRetirement(ids, [id], 'boundary', committed) }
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
    return Boolean(target && entry && !linkedEntries.has(entry) && !applyingUnits.has(id) && !target.redo.length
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
  function undo(id = activeUnit.value): string | undefined {
    const linked = units[id]?.undo.at(-1)
    if (linked && linkedEntries.has(linked)) return replayLinked(id, 'undo')
    for (const guard of writeGuards.get(id) ?? []) guard()
    const target = units[id]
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
  function redo(id = activeUnit.value): string | undefined {
    const linked = units[id]?.redo.at(-1)
    if (linked && linkedEntries.has(linked)) return replayLinked(id, 'redo')
    for (const guard of writeGuards.get(id) ?? []) guard()
    const target = units[id]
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
    const target = units[id], retired = retirement([...(target?.undo ?? []), ...(target?.redo ?? [])])
    const ids = [...new Set([id, ...retired.ownerIds])]
    beginLinked(ids)
    let committed = false
    try {
      retired.commit()
      delete units[id]
      unit(id)
      committed = true
    } finally { endRetirement(ids, [id], 'clear', committed) }
  }
  function discardEntries(id: string): void {
    const target = units[id], retired = retirement([...(target?.undo ?? []), ...(target?.redo ?? [])])
    const ids = [...new Set([id, ...retired.ownerIds])]
    beginLinked(ids)
    let committed = false
    try {
      retired.commit()
      if (target) { target.undo = []; target.redo = [] }
      committed = true
    } finally { endRetirement(ids, [], 'retire', committed) }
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
      if (applyingUnits.has(id)) throw new Error('内容历史正在发布，不能卸载协作适配器。')
      // Once remote authors have been merged, old whole-model callbacks must
      // never become the fallback for these collaboration entries.
      const entries = [...(units[id]?.undo ?? []), ...(units[id]?.redo ?? [])].filter(entry => adaptedEntries.get(entry)?.adapter === adapter)
      const retired = retirement(entries), ids = [...new Set([id, ...retired.ownerIds])]
      beginLinked(ids)
      try {
        contentAdapters.delete(id)
        retired.commit()
        for (const list of [units[id]?.undo, units[id]?.redo]) if (list) {
          for (let index = list.length - 1; index >= 0; index--) if (retired.entries.has(list[index]!)) list.splice(index, 1)
        }
      } finally { endRetirement(ids, [], 'retire', true) }
    }
  }
  function registerWriteGuard(id: string, guard: () => void): () => void {
    const guards = writeGuards.get(id) ?? new Set<() => void>(); guards.add(guard); writeGuards.set(id, guards)
    return () => { guards.delete(guard); if (!guards.size && writeGuards.get(id) === guards) writeGuards.delete(id) }
  }
  return { units, activeUnit, applyingDepth, canUndo, canRedo, isApplying, activate, execute, executeLinked, publishDerived, publishBoundary, prepareDerivedCacheRebase, canAmend, amend, amendWithReceipt, undo, redo, clear, discardEntries, captureSavepoint, markSaved, isDirty, onSettled, bindContentAdapter, registerWriteGuard }
})
