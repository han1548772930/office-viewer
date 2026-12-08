import { markRaw, shallowRef, toRaw, type ShallowRef } from 'vue'
import type { ExcelWorkbookView } from '../../services/excelViewAdapter.ts'

interface SnapshotState {
  revision: ShallowRef<number>
}

const snapshots = new WeakMap<object, SnapshotState>()
const originals = new WeakMap<object, object>()

/** Read the JSON data without subscribing to or materializing nested view proxies. */
export function rawSheetViewSnapshot<T extends object>(value: T): T {
  const raw = toRaw(value)
  return (originals.get(raw) ?? raw) as T
}

/** Undefined means a host-owned DTO still needs the ordinary deep watch. */
export function sheetViewSnapshotRevision(value: ExcelWorkbookView | undefined): number | undefined {
  return value && snapshots.get(toRaw(value))?.revision.value
}

/** A workbench publication is already a detached JSON snapshot. Observe later
 * host edits lazily, so accepting its v-model echo does not subscribe to every
 * property of every cell. The version and proxy cache never enter saved data.
 * External DTOs keep their existing Vue observation path. */
export function observeSheetViewSnapshot(value: ExcelWorkbookView): ExcelWorkbookView {
  const raw = rawSheetViewSnapshot(value)
  const state: SnapshotState = { revision: shallowRef(0) }
  const proxies = new WeakMap<object, object>()
  function observe<T extends object>(target: T): T {
    const previous = proxies.get(target)
    if (previous) return previous as T
    const proxy = new Proxy(markRaw(target), {
      get(object, key, receiver) {
        // Consumers can also watch a field or a computed projection of this DTO.
        void state.revision.value
        const result: unknown = Reflect.get(object, key, receiver)
        if (result === null || typeof result !== 'object') return result
        const descriptor = Reflect.getOwnPropertyDescriptor(object, key)
        if (descriptor && !descriptor.configurable && 'value' in descriptor && !descriptor.writable) return result
        return observe(result)
      },
      set(object, key, next) {
        const unwrapped = next !== null && typeof next === 'object' ? rawSheetViewSnapshot(next) : next
        const changed = !Object.hasOwn(object, key) || !Object.is(Reflect.get(object, key), unwrapped)
        const accepted = Reflect.set(object, key, unwrapped)
        if (accepted && changed) state.revision.value++
        return accepted
      },
      deleteProperty(object, key) {
        const existed = Object.hasOwn(object, key)
        const accepted = Reflect.deleteProperty(object, key)
        if (accepted && existed) state.revision.value++
        return accepted
      },
      defineProperty(object, key, descriptor) {
        const next = 'value' in descriptor && descriptor.value !== null && typeof descriptor.value === 'object'
          ? { ...descriptor, value: rawSheetViewSnapshot(descriptor.value) } : descriptor
        const accepted = Reflect.defineProperty(object, key, next)
        if (accepted) state.revision.value++
        return accepted
      },
    })
    proxies.set(target, proxy)
    originals.set(proxy, target)
    return proxy
  }
  const published = observe(raw)
  snapshots.set(published, state)
  return published
}
