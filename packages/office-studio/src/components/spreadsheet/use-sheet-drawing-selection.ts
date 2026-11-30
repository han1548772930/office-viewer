import { computed, onScopeDispose, shallowRef, watch } from 'vue'
import type { OfficeStudio } from '../../api/office-studio.ts'
import { bindSheetDrawingSelection, getSheetDrawingSelection, hasSheetDrawingSelection, setSheetDrawingSelection } from '../../api/sheet-drawing-selection.ts'
import type { SheetDrawingRef } from '../../domain/sheet-drawings.ts'
import { drawingGraph, drawingRefKey, normalizeDrawingRef, type SheetDrawingScene } from '../../features/drawing-groups/index.ts'

interface DrawingSelectionContext {
  studio(): OfficeStudio | undefined
  unitId(): string | undefined
  sheetId(): string
  active(): boolean
  scene(): SheetDrawingScene | undefined
  selectionScene?(): SheetDrawingScene | undefined
  nativeSelection(): readonly SheetDrawingRef[]
  applyNative(refs: readonly SheetDrawingRef[]): void
}

/** A selected group and one of its descendants cannot both receive the same gesture. */
export function normalizeSheetDrawingUiSelection(scene: SheetDrawingScene | undefined, input: readonly SheetDrawingRef[]): SheetDrawingRef[] {
  if (!scene) return []
  const graph = drawingGraph(scene), selected = new Map<string, SheetDrawingRef>()
  for (const value of input) {
    const ref = normalizeDrawingRef(value), key = drawingRefKey(ref)
    if (ref.kind === 'group' ? graph.groups.has(ref.id) : graph.objects.has(key)) selected.set(key, ref)
  }
  return [...selected.values()].filter(ref => {
    let parent = graph.parents.get(drawingRefKey(ref)) ?? null
    while (parent !== null) {
      if (selected.has(drawingRefKey({ kind: 'group', id: parent }))) return false
      parent = graph.parents.get(drawingRefKey({ kind: 'group', id: parent })) ?? null
    }
    return true
  })
}

/** This broker owns only view selection. Content history remains in OfficeStudio. */
export function useSheetDrawingSelection(context: DrawingSelectionContext) {
  const refs = shallowRef<SheetDrawingRef[]>([]), scene = computed(() => context.scene())
  const selectionScene = computed(() => context.selectionScene?.() ?? scene.value)
  const sessions = new Map<string, SheetDrawingRef[]>()
  let synchronizing = false, initialized = false, binding: { dispose(): void } | undefined, previousStudio = context.studio()
  const key = () => `${context.unitId() ?? 'standalone'}\u0000${context.sheetId()}`
  let boundKey: string | undefined, boundStudio: OfficeStudio | undefined
  const boundContextCurrent = () => boundKey === key() && boundStudio === context.studio()
  function set(input: readonly SheetDrawingRef[], publish = true): void {
    const next = normalizeSheetDrawingUiSelection(selectionScene.value, input)
    const previousSync = synchronizing
    synchronizing = true
    try {
      if (JSON.stringify(refs.value) !== JSON.stringify(next)) refs.value = next
      sessions.set(key(), next.map(ref => ({ ...ref })))
      context.applyNative(next)
    } finally { synchronizing = previousSync }
    const api = context.studio(), unitId = context.unitId()
    if (publish && context.active() && api && unitId && !api.isDisposed) setSheetDrawingSelection(api, unitId, context.sheetId(), next)
  }
  function select(ref?: SheetDrawingRef, additive = false, preserve = false): void {
    if (!context.active()) return
    if (!ref) { set([]); return }
    const target = normalizeDrawingRef(ref), targetKey = drawingRefKey(target), selected = refs.value.some(value => drawingRefKey(value) === targetKey)
    if (additive) {
      if (selected) { set(refs.value.filter(value => drawingRefKey(value) !== targetKey)); return }
      const graph = selectionScene.value ? drawingGraph(selectionScene.value) : undefined
      const related = (candidate: SheetDrawingRef): boolean => {
        if (!graph) return false
        for (const [child, ancestor] of [[candidate, target], [target, candidate]] as const) {
          if (ancestor.kind !== 'group') continue
          let parent = graph.parents.get(drawingRefKey(child)) ?? null
          while (parent !== null) {
            if (parent === ancestor.id) return true
            parent = graph.parents.get(drawingRefKey({ kind: 'group', id: parent })) ?? null
          }
        }
        return false
      }
      set([...refs.value.filter(value => !related(value)), target])
    } else if (preserve && selected) set([...refs.value.filter(value => drawingRefKey(value) !== targetKey), target])
    else set([target])
  }
  watch([() => context.studio(), () => context.unitId(), () => context.sheetId(), () => context.active()], ([api, unitId], _old, onCleanup) => {
    binding?.dispose(); binding = undefined
    boundKey = key(); boundStudio = api
    if (api !== previousStudio) { sessions.clear(); previousStudio = api }
    const saved = api && unitId && hasSheetDrawingSelection(api, unitId, context.sheetId()) ? getSheetDrawingSelection(api, unitId, context.sheetId()) : undefined
    set(saved ?? sessions.get(key()) ?? (initialized ? [] : context.nativeSelection()), false)
    initialized = true
    if (context.active() && api && unitId && !api.isDisposed) {
      binding = bindSheetDrawingSelection(api, unitId, () => ({ sheetId: context.sheetId(), refs: refs.value }), selection => {
        if (selection.sheetId === context.sheetId() && context.active()) set(selection.refs, false)
      })
      setSheetDrawingSelection(api, unitId, context.sheetId(), refs.value)
    }
    const owner = binding
    onCleanup(() => { owner?.dispose(); if (binding === owner) binding = undefined })
  }, { immediate: true, flush: 'sync' })
  watch(() => context.nativeSelection(), native => {
    const represented = refs.value.every(ref => ref.kind === 'image')
      || refs.value.length === 1 && ['chart', 'slicer', 'timeline'].includes(refs.value[0]!.kind)
    if (!native.length && refs.value.length && !represented) return
    if (!synchronizing && context.active() && boundContextCurrent()) set(native)
  }, { deep: true, flush: 'sync' })
  // API publication can precede the parent render that refreshes the visible
  // scene. Validate new group IDs against the committed author model.
  watch([scene, selectionScene], () => { if (boundContextCurrent()) set(refs.value) }, { flush: 'sync' })
  onScopeDispose(() => { binding?.dispose(); sessions.clear() })
  return { refs, scene, select, set }
}
