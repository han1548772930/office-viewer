import { computed, onActivated, onDeactivated, onUnmounted, ref, shallowRef, watch } from 'vue'
import type { SheetDrawingAffineGeometry, SheetDrawingAlignType, SheetDrawingLeafRef, SheetDrawingMoveDirection, SheetDrawingRef } from '../../domain/sheet-drawings.ts'
import type { DrawCommand } from '../../rendering/contracts.ts'
import type { IRotationHandleObstacle, IRotationHandlePlacement } from '../../rendering/drawing-transformer-rotation.ts'
import type { GridViewport, SpreadsheetGeometry } from '../../rendering/spreadsheet/layout.ts'
import { drawingDescendants, drawingGraph, drawingGroupFrame, drawingRefKey, planDrawingGroup, planDrawingSelectionTransform, planDrawingUngroup,
  SHEET_DRAWING_GROUP_COMMAND_IDS, sheetDrawingMoveDirectionForKey, type SheetDrawingScene, type SheetDrawingTransaction } from '../../features/drawing-groups/index.ts'
import { drawingGroupFrameDelta } from '../../features/drawing-groups/drawing-group-geometry.ts'
import { drawingResizeHandleAllowed } from '../../features/drawing-groups/drawing-transform-policy.ts'
import { hitSheetDrawingFrame, pickSheetDrawing, sheetDrawingWorldPoint, type SheetDrawingHandle, type SheetDrawingPaneLayout } from '../../features/sheet-drawings/sheet-drawing-viewport.ts'
import { hitSheetDrawingControlPanes, sheetDrawingControlCommands, sheetDrawingControlPanes } from '../../features/sheet-drawings/sheet-drawing-controls.ts'
import { sheetDrawingPointerFrame } from '../../features/sheet-drawings/sheet-drawing-pointer.ts'
import { sheetDrawingKeyboardAllowed } from '../../features/sheet-drawings/sheet-drawing-keyboard.ts'

interface DrawingCanvasContext {
  scene(): SheetDrawingScene | undefined
  geometry(): SpreadsheetGeometry
  viewport(): GridViewport
  selection(): readonly SheetDrawingRef[]
  revision(): number | undefined
  unitId?(): string | undefined
  generation?(): number | undefined
  userId(): string
  blocked(): boolean
  contentEditing?(): boolean
  contentControlAt?(ref: SheetDrawingLeafRef, position: { x: number; y: number }, pane: SheetDrawingPaneLayout): boolean
  keepRatio?(): boolean
  shapeKeepRatio?(): boolean | undefined
  controlObstacles?(): readonly IRotationHandleObstacle[]
  color(): string
  background(): string
  visible(ref: SheetDrawingLeafRef, geometry: SheetDrawingAffineGeometry): boolean
  hit?(ref: SheetDrawingLeafRef, world: { x: number; y: number }): boolean
  select(ref?: SheetDrawingRef, additive?: boolean, preserve?: boolean): void
  command(id: string, input: { sheetId: string; selection: SheetDrawingRef[]; expectedSelection?: SheetDrawingRef[]; expectedRevision?: number;
    unitId?: string; expectedHistoryGeneration?: number; host?: { unitId: string; sheetId: string };
    frame?: SheetDrawingAffineGeometry; delta?: SheetDrawingAffineGeometry['matrix']; groupId?: string; arrangeType?: 'front' | 'forward' | 'back' | 'backward'; alignType?: SheetDrawingAlignType;
    direction?: SheetDrawingMoveDirection; step?: 1 | 10 }): void
  focus(): void
  capture(pointerId: number): void
  release(pointerId: number): void
  render(): void
}
interface DrawingGesture {
  scene: SheetDrawingScene
  signature: string
  selection: SheetDrawingRef[]
  frame: SheetDrawingAffineGeometry
  preview: SheetDrawingAffineGeometry
  start: { x: number; y: number }
  pane: Pick<SheetDrawingPaneLayout, 'frozenX' | 'frozenY' | 'sheetOriginX' | 'sheetOriginY'>
  viewport: GridViewport
  handle?: SheetDrawingHandle
  pointerId: number
  revision?: number
  userId: string
  unitId?: string
  generation?: number
  cursor: string
  keepRatio?: boolean
  transaction?: SheetDrawingTransaction
}
export function useSheetDrawingCanvas(context: DrawingCanvasContext) {
  const gesture = shallowRef<DrawingGesture>(), error = ref('')
  const rotationSides = new Map<string, IRotationHandlePlacement['side']>()
  const editingGroupId = ref<string>()
  let active = true, disposed = false
  const selection = computed(() => context.selection().map(ref => ({ ...ref })))
  const graph = computed(() => { const scene = context.scene(); return scene ? drawingGraph(scene) : undefined })
  const sharedControls = computed(() => selection.value.length > 1 || selection.value.some(ref =>
    graph.value?.parents.get(drawingRefKey(ref)) != null || ref.kind === 'group' || ref.kind === 'shape' || ref.kind === 'slicer' || ref.kind === 'timeline'))
  const frame = computed(() => {
    const index = graph.value
    if (!index || !selection.value.length) return undefined
    const geometries = selection.value.flatMap(ref => {
      const geometry = ref.kind === 'group' ? index.groups.get(ref.id)?.frame : index.objects.get(drawingRefKey(ref))?.geometry
      return geometry ? [geometry] : []
    })
    return geometries.length === selection.value.length ? geometries.length === 1 ? geometries[0]! : drawingGroupFrame(geometries) : undefined
  })
  const editable = computed(() => {
    const index = graph.value
    if (!index || !selection.value.length || context.blocked()) return false
    return drawingDescendants(index, selection.value).every(ref => {
      if (ref.kind === 'group') return true
      const object = index.objects.get(drawingRefKey(ref))
      return !!object && object.editable !== false && object.available !== false && context.visible(ref, object.geometry)
    })
  })
  const transformable = computed(() => editable.value && !!graph.value && drawingDescendants(graph.value, selection.value).every(ref =>
    ref.kind === 'group' || graph.value!.objects.get(drawingRefKey(ref))?.transformable !== false))
  const selectedObjects = computed(() => graph.value ? drawingDescendants(graph.value, selection.value).flatMap(ref => {
    const object = graph.value!.objects.get(drawingRefKey(ref)); return object ? [object] : []
  }) : [])
  const ratioRequired = computed(() => !!context.keepRatio?.() || selectedObjects.value.some(object => object.resizeBehavior === 'aspect-ratio'))
  const panelRatio = ref(false)
  const keepRatio = computed(() => ratioRequired.value || (context.shapeKeepRatio?.() ?? panelRatio.value))
  const allowedHandle = (handle: SheetDrawingHandle) => drawingResizeHandleAllowed(selectedObjects.value, handle)
  const hitControls = (position: { x: number; y: number }, pointerType?: string): { layout: SheetDrawingPaneLayout; handle?: SheetDrawingHandle; cursor?: string } | undefined => {
    const hit = transformable.value ? hitSheetDrawingControlPanes(layouts.value, position, pointerType) : undefined
    return hit ?? hitSheetDrawingFrame(layouts.value, position, false)
  }
  const layouts = computed(() => sharedControls.value && frame.value ? sheetDrawingControlPanes(context.geometry(), context.viewport(), gesture.value?.preview ?? frame.value,
    { allowedHandle, previousSides: rotationSides, obstacles: context.controlObstacles?.() }) : [])
  const canGroup = computed(() => {
    const scene = context.scene()
    return !!scene && editable.value && planDrawingGroup(scene, { selection: selection.value, groupId: '__group_capability__' }).status === 'ready'
  })
  const canUngroup = computed(() => {
    const scene = context.scene()
    return !!scene && editable.value && planDrawingUngroup(scene, { selection: selection.value }).status === 'ready'
  })
  const commands = computed<DrawCommand[]>(() => layouts.value.flatMap(layout =>
    sheetDrawingControlCommands(layout.controls, context.color(), context.background(), transformable.value)))
  const previewGeometry = computed(() => new Map((gesture.value?.transaction?.geometryChanges ?? []).map(change => [drawingRefKey(change.ref), change.after])))
  const menuPosition = computed(() => {
    if (context.blocked() || !sharedControls.value) return undefined
    const layout = layouts.value[0], view = context.viewport()
    if (!layout) return
    const topEdge = Math.min(layout.bounds.y, ...layout.controls.resize.map(control =>
      control.center.y - (Math.abs(Math.sin(control.angle)) * control.width + Math.abs(Math.cos(control.angle)) * control.height + 1.5) / 2))
    return { left: Math.max(44, Math.min(view.width - 270, Math.max(layout.bounds.x, layout.clip.x))),
      top: Math.max(26, Math.min(view.height - 36, Math.max(topEdge, layout.clip.y) - 34)) }
  })
  const pick = (position: { x: number; y: number }) => {
    const scene = context.scene()
    return scene ? pickSheetDrawing(scene, context.geometry(), context.viewport(), position, { editingGroupId: editingGroupId.value, visible: context.visible, hit: context.hit }) : undefined
  }
  function current(state: DrawingGesture): boolean {
    return active && !disposed && !context.blocked() && context.revision() === state.revision && context.userId() === state.userId
      && context.unitId?.() === state.unitId && context.generation?.() === state.generation
      && JSON.stringify(context.scene()) === state.signature && JSON.stringify(selection.value) === JSON.stringify(state.selection)
      && (['zoom', 'scrollLeft', 'scrollTop', 'width', 'height', 'headerWidth', 'headerHeight'] as const).every(key => context.viewport()[key] === state.viewport[key])
      && transformable.value
  }
  function cancel(): void {
    const pointerId = gesture.value?.pointerId
    gesture.value = undefined
    if (pointerId !== undefined) context.release(pointerId)
    context.render()
  }
  function begin(position: { x: number; y: number }, event: PointerEvent): boolean {
    if (!active || disposed || context.blocked() || event.button !== 0 && event.button !== 2) return false
    let hit = pick(position)
    if (!hit && editingGroupId.value) { editingGroupId.value = undefined; hit = pick(position) }
    const additive = event.shiftKey || event.ctrlKey || event.metaKey,
      control = sharedControls.value ? hitControls(position, event.pointerType) : undefined
    if (control?.handle && event.button === 0) return start(control.layout, control.handle)
    if (!hit) {
      if (control && selection.value.some(ref => ref.kind === 'group') && !additive && event.button === 0) return start(control.layout)
      return false
    }
    // Native filter controls retain their Ctrl/Shift semantics. Group frames and outer handles still own transforms.
    if ((hit.target.kind === 'slicer' || hit.target.kind === 'timeline') && context.contentControlAt?.(hit.target, position, hit.layout)) return false
    if (additive) { context.select(hit.target, true); event.preventDefault(); event.stopPropagation(); context.focus(); return true }
    const selected = selection.value.some(ref => drawingRefKey(ref) === drawingRefKey(hit!.target))
    // A single filter remains an interactive control; its outer transform handles are handled above.
    if (selection.value.length <= 1 && (hit.target.kind === 'slicer' || hit.target.kind === 'timeline')) return false
    if (hit.target.kind !== 'group' && hit.target.kind !== 'shape' && !(sharedControls.value && selected)) return false
    context.select(hit.target, false, selected)
    event.preventDefault(); event.stopPropagation(); context.focus()
    if (event.button !== 0 || !transformable.value || !frame.value) return true
    return start(hit.layout)
    function start(pane: SheetDrawingPaneLayout, handle?: SheetDrawingHandle): boolean {
      const scene = context.scene(), before = frame.value
      if (!scene || !before || !transformable.value) return true
      error.value = ''
      const state: DrawingGesture = { scene, signature: JSON.stringify(scene), selection: selection.value.map(ref => ({ ...ref })), frame: before, preview: before,
        start: sheetDrawingWorldPoint(context.viewport(), position, pane), pane, viewport: { ...context.viewport() }, handle,
        pointerId: event.pointerId, revision: context.revision(), userId: context.userId(), unitId: context.unitId?.(), generation: context.generation?.(),
        cursor: control?.cursor ?? 'move',
        keepRatio: keepRatio.value }
      gesture.value = state
      event.preventDefault(); event.stopPropagation(); context.focus()
      if (gesture.value !== state || !current(state)) { cancel(); return true }
      try { context.capture(event.pointerId) } catch (reason) { cancel(); error.value = reason instanceof Error ? reason.message : '无法捕获绘图指针。' }
      context.render(); return true
    }
  }
  function move(position: { x: number; y: number }, event: PointerEvent): boolean {
    const state = gesture.value
    if (!state || state.pointerId !== event.pointerId) return false
    if (!current(state)) { cancel(); return true }
    try {
      const preview = sheetDrawingPointerFrame(state.frame, state.start, sheetDrawingWorldPoint(state.viewport, position, state.pane), state.handle,
        { altKey: event.altKey, shiftKey: event.shiftKey, strictRatio: !!state.keepRatio && !!state.handle && state.handle !== 'rotate',
          group: state.selection.length > 1 || state.selection.some(ref => ref.kind === 'group'),
          keepRatio: state.selection.length === 1 && state.selection[0]?.kind === 'shape' && context.shapeKeepRatio?.() !== false }),
        plan = planDrawingSelectionTransform(state.scene, { selection: state.selection, delta: drawingGroupFrameDelta(state.frame, preview) })
      if (plan.status === 'rejected') throw new Error(plan.message)
      gesture.value = { ...state, preview, transaction: plan.status === 'ready' ? plan.transaction : undefined }
      error.value = ''; context.render()
    } catch (reason) { gesture.value = { ...state, transaction: undefined }; error.value = reason instanceof Error ? reason.message : '绘图变换失败。' }
    event.preventDefault(); return true
  }
  function end(position: { x: number; y: number }, event: PointerEvent): boolean {
    const state = gesture.value
    if (!state || state.pointerId !== event.pointerId) return false
    if (event.type !== 'pointerup' || !current(state)) { cancel(); return true }
    move(position, event)
    const final = gesture.value
    cancel()
    if (final?.transaction && current(final)) context.command(SHEET_DRAWING_GROUP_COMMAND_IDS.transform, { sheetId: state.scene.sheetId,
      selection: state.selection, expectedSelection: state.selection, expectedRevision: state.revision,
      expectedHistoryGeneration: state.generation, ...(state.unitId ? { unitId: state.unitId, host: { unitId: state.unitId, sheetId: state.scene.sheetId } } : {}),
      delta: drawingGroupFrameDelta(state.frame, final.preview) })
    return true
  }
  function selectAt(position: { x: number; y: number }): boolean {
    const hit = pick(position)
    if (!hit || hit.target.kind !== 'group' && hit.target.kind !== 'shape' && !sharedControls.value) return false
    context.select(hit.target, false, selection.value.some(ref => drawingRefKey(ref) === drawingRefKey(hit.target))); return true
  }
  function enterGroup(position: { x: number; y: number }): boolean {
    const hit = pick(position)
    if (hit?.target.kind !== 'group') return false
    editingGroupId.value = hit.target.id
    const child = pick(position)
    context.select(child?.target); context.render(); return true
  }
  function run(id: string, extra: { frame?: SheetDrawingAffineGeometry; arrangeType?: 'front' | 'forward' | 'back' | 'backward'; alignType?: SheetDrawingAlignType } = {}): void {
    const scene = context.scene()
    if (!active || disposed || !scene || !selection.value.length || !editable.value) return
    if (id === SHEET_DRAWING_GROUP_COMMAND_IDS.transform) {
      if (!transformable.value || !extra.frame || selection.value.length !== 1 || gesture.value) return
      const plan = planDrawingSelectionTransform(scene, { selection: selection.value, frame: extra.frame })
      error.value = plan.status === 'rejected' ? plan.message : ''
      if (plan.status !== 'ready') return
    }
    const selected = selection.value.map(ref => ({ ...ref })), revision = context.revision(), generation = context.generation?.(), unitId = context.unitId?.(),
      userId = context.userId(), signature = JSON.stringify(scene)
    cancel()
    if (!active || disposed || context.blocked() || !editable.value || revision !== context.revision() || generation !== context.generation?.()
      || unitId !== context.unitId?.() || userId !== context.userId() || signature !== JSON.stringify(context.scene())
      || JSON.stringify(selected) !== JSON.stringify(selection.value)) return
    context.command(id, { sheetId: scene.sheetId, selection: selected, expectedSelection: selected, expectedRevision: revision,
      expectedHistoryGeneration: generation, ...(unitId ? { unitId, host: { unitId, sheetId: scene.sheetId } } : {}), ...extra })
  }
  function keydown(event: KeyboardEvent): boolean {
    if (!active || disposed || !sheetDrawingKeyboardAllowed(event) || context.blocked() || !sharedControls.value) return false
    if (selection.value.length === 1 && context.contentEditing?.() && event.key !== 'Delete' && event.key !== 'Backspace'
      && !((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 'g')) return false
    if (event.key === 'Escape') {
      if (gesture.value) cancel()
      else if (editingGroupId.value) { const id = editingGroupId.value; editingGroupId.value = undefined; context.select({ kind: 'group', id }) }
      else context.select()
    } else if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 'g') {
      if (event.shiftKey ? canUngroup.value : canGroup.value) run(event.shiftKey ? SHEET_DRAWING_GROUP_COMMAND_IDS.ungroup : SHEET_DRAWING_GROUP_COMMAND_IDS.group)
    } else if ((event.key === 'Delete' || event.key === 'Backspace') && !event.ctrlKey && !event.metaKey && !event.altKey) run('sheet.command.remove-sheet-drawings')
    else if (['ArrowLeft', 'ArrowRight', 'ArrowUp', 'ArrowDown'].includes(event.key) && !event.ctrlKey && !event.metaKey && !event.altKey) {
      const scene = context.scene(), direction = sheetDrawingMoveDirectionForKey(event.key)
      if (scene && direction !== undefined && transformable.value && !gesture.value) {
        const unitId = context.unitId?.(), selected = selection.value.map(ref => ({ ...ref }))
        context.command(SHEET_DRAWING_GROUP_COMMAND_IDS.move, { sheetId: scene.sheetId, selection: selected, expectedSelection: selected,
          expectedRevision: context.revision(), expectedHistoryGeneration: context.generation?.(),
          ...(unitId ? { unitId, host: { unitId, sheetId: scene.sheetId } } : {}), direction, step: event.shiftKey ? 10 : 1 })
      }
    } else return false
    event.preventDefault(); event.stopPropagation(); return true
  }
  watch(() => JSON.stringify([context.unitId?.(), context.scene()?.sheetId, selection.value]), () => { rotationSides.clear(); panelRatio.value = false }, { flush: 'sync' })
  watch([() => context.scene(), () => context.selection(), () => context.revision(), () => context.generation?.(), () => context.unitId?.(), () => context.userId(), () => context.blocked(), () => context.viewport()], () => {
    if (gesture.value && !current(gesture.value)) cancel()
    if (editingGroupId.value && !context.scene()?.state.groups.some(group => group.id === editingGroupId.value)) editingGroupId.value = undefined
  }, { deep: true, flush: 'sync' })
  onActivated(() => { active = true })
  onDeactivated(() => { active = false; cancel(); editingGroupId.value = undefined })
  onUnmounted(() => { disposed = true; active = false; cancel() })
  return { commands, selection, frame, allowedHandle, ratioRequired, panelRatio, keepRatio, sharedControls, editable, transformable, canGroup, canUngroup, menuPosition, previewGeometry, error, editingGroupId,
    hasGesture: () => !!gesture.value,
    dragCursor: () => gesture.value?.cursor,
    controlCursor: (position: { x: number; y: number }, pointerType?: string) => {
      const control = hitControls(position, pointerType)
      return control?.cursor
    },
    bodyCursor: (target: SheetDrawingRef) => {
      const index = graph.value
      return !context.blocked() && index && drawingDescendants(index, [target]).every(ref => {
        if (ref.kind === 'group') return true
        const object = index.objects.get(drawingRefKey(ref))
        return object && object.editable !== false && object.transformable !== false
      }) ? 'move' : 'default'
    },
    hasControlAt: (position: { x: number; y: number }, pointerType?: string) => Boolean(hitControls(position, pointerType)?.handle),
    pick, begin, move, end, cancel, selectAt, enterGroup, keydown, run }
}
