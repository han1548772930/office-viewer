import { computed, onActivated, onDeactivated, onUnmounted, ref, shallowRef, watch } from 'vue'
import type { SheetDrawingAffineGeometry, SheetDrawingRef, SheetDrawingShapeDTO } from '../../domain/sheet-drawings.ts'
import type { ShapeRenderInput } from '../../domain/sheet-shapes.ts'
import type { DrawCommand } from '../../rendering/contracts.ts'
import type { GridViewport, SpreadsheetGeometry } from '../../rendering/spreadsheet/layout.ts'
import type { SheetDrawingScene } from '../../features/drawing-groups/index.ts'
import { sheetDrawingPaneLayouts, sheetDrawingWorldPoint, type SheetDrawingPaneLayout } from '../../features/sheet-drawings/sheet-drawing-viewport.ts'
import { sheetDrawingPointInPane } from '../../features/sheet-drawings/sheet-drawing-controls.ts'
import { shapeAtEditHandle, searchShapeConnectionSites, shapeEditControls, shapeEditHandleId, type ShapeEditControl, type ShapeEditHandle } from '../../features/sheet-shapes/shape-edit-handles.ts'
import type { SheetShapeCommandInput } from '../../api/sheet-shape-commands.ts'
import { SHEET_SHAPE_COMMANDS } from '../../api/sheet-shape-commands.ts'
import { sheetDrawingKeyboardAllowed } from '../../features/sheet-drawings/sheet-drawing-keyboard.ts'

interface Context {
  unitId(): string | undefined; sheetId(): string; shapes(): readonly SheetDrawingShapeDTO[]; scene(): SheetDrawingScene | undefined
  geometry(): SpreadsheetGeometry; viewport(): GridViewport; selection(): readonly SheetDrawingRef[]
  geometryPreview?(id: string): SheetDrawingAffineGeometry | undefined
  revision(): number | undefined; generation(): number | undefined; userId(): string; blocked(): boolean
  canEdit(shape: ShapeRenderInput, candidate: ShapeRenderInput, owners: readonly ShapeRenderInput[]): boolean
  canBind(shape: ShapeRenderInput): boolean
  color(): string; background(): string; adjustmentColor(): string; connectedColor(): string
  command(id: string, input: SheetShapeCommandInput): void
  capture(id: number): void; release(id: number): void; focus(): void; render(): void
}
interface Gesture {
  shape: ShapeRenderInput; preview: ShapeRenderInput; handle: ShapeEditHandle; signature: string
  viewport: GridViewport; pane?: Pick<SheetDrawingPaneLayout, 'frozenX' | 'frozenY' | 'sheetOriginX' | 'sheetOriginY'>; pointerId?: number
  revision?: number; generation?: number; userId: string; unitId?: string; sheetId: string; selection: SheetDrawingRef[]
  world: { x: number; y: number }; mode: 'pointer' | 'keyboard'; changed: boolean
}
interface PositionedControl extends ShapeEditControl { point: { x: number; y: number }; pane: SheetDrawingPaneLayout }
const sameView = (left: GridViewport, right: GridViewport) => (['width', 'height', 'zoom', 'scrollLeft', 'scrollTop', 'headerWidth', 'headerHeight'] as const).every(key => left[key] === right[key])
export function useSheetShapeHandles(context: Context) {
  const gesture = shallowRef<Gesture>(), focused = ref<string>(), error = ref(''), siteWarning = ref('')
  let active = true, disposed = false
  const owners = computed<ShapeRenderInput[]>(() => context.shapes().map(shape => ({ ...shape, geometry: context.geometryPreview?.(shape.id)
    ?? context.scene()?.objects.find(owner => owner.ref.kind === 'shape' && owner.ref.id === shape.id)?.geometry ?? shape.geometry }))),
    owner = computed(() => { const selected = context.selection(); return selected.length === 1 && selected[0]?.kind === 'shape' ? owners.value.find(shape => shape.id === selected[0]!.id) : undefined }),
    signature = computed(() => JSON.stringify([context.shapes(), context.scene(), context.selection()])),
    visibleOwner = computed(() => gesture.value?.preview ?? owner.value),
    editable = computed(() => { const shape = owner.value; return !!shape && !context.blocked() && shape.visible !== false && shape.selectable !== false && context.canEdit(shape, shape, owners.value) }),
    controls = computed(() => { try { return visibleOwner.value && editable.value ? shapeEditControls(visibleOwner.value, { shapes: owners.value }) : [] } catch (reason) { error.value = reason instanceof Error ? reason.message : '形状调整点无法解析。'; return [] } }),
    positioned = computed<PositionedControl[]>(() => {
      const shape = visibleOwner.value
      if (!shape || !editable.value) return []
      const view = context.viewport(), grid = context.geometry()
      return sheetDrawingPaneLayouts(grid, view, shape.geometry, true).flatMap(pane => controls.value.flatMap(control => {
        const point = { x: grid.headerWidth + (control.world.x - grid.sheetOriginX) * view.zoom - (pane.frozenX ? 0 : view.scrollLeft),
          y: grid.headerHeight + (control.world.y - grid.sheetOriginY) * view.zoom - (pane.frozenY ? 0 : view.scrollTop) }
        return sheetDrawingPointInPane(point, pane.clip) ? [{ ...control, point, pane }] : []
      }))
    })
  const focusedLabel = computed(() => controls.value.find(control => shapeEditHandleId(control.handle) === focused.value)?.label),
    commands = computed<DrawCommand[]>(() => {
      const result: DrawCommand[] = []
      for (const control of positioned.value) {
        const { x, y } = control.point, color = control.handle.kind === 'adjust' ? context.adjustmentColor() : control.bound ? context.connectedColor() : context.color(), clip = control.pane.clip
        if (control.handle.kind === 'adjust') result.push({ kind: 'polygon', points: [{ x, y: y - 5 }, { x: x + 5, y }, { x, y: y + 5 }, { x: x - 5, y }], fill: color, clip })
        else result.push({ kind: 'rect', x: x - 4, y: y - 4, width: 8, height: 8, fill: control.bound ? color : context.background(), stroke: color, strokeWidth: 1.5, pixelSnap: true, clip })
        if (focused.value === shapeEditHandleId(control.handle)) result.push({ kind: 'rect', x: x - 7, y: y - 7, width: 14, height: 14, fill: 'transparent', stroke: context.color(), strokeWidth: 1, pixelSnap: true, clip })
      }
      const state = gesture.value
      if (state?.handle.kind === 'endpoint') {
        const view = context.viewport(), grid = context.geometry(), search = searchShapeConnectionSites(owners.value, state.shape.id, context.canBind), sites = search.sites, panes = sheetDrawingPaneLayouts(grid, view, state.shape.geometry, true)
        siteWarning.value = search.unresolved.length ? `${search.unresolved.length}个对象的连接点无法解析：${search.unresolved.map(value => value.shapeId).join('、')}` : ''
        for (const pane of panes) for (const site of sites) {
          const x = grid.headerWidth + (site.point.x - grid.sheetOriginX) * view.zoom - (pane.frozenX ? 0 : view.scrollLeft),
            y = grid.headerHeight + (site.point.y - grid.sheetOriginY) * view.zoom - (pane.frozenY ? 0 : view.scrollTop)
          if (sheetDrawingPointInPane({ x, y }, pane.clip)) result.push({ kind: 'rect', x: x - 3, y: y - 3, width: 6, height: 6, fill: context.background(), stroke: context.connectedColor(), strokeWidth: 1, pixelSnap: true, clip: pane.clip })
        }
      }
      return result.map(command => ({ ...command, drawingOverlay: true }))
    })
  function current(state: Gesture): boolean {
    return active && !disposed && !context.blocked() && signature.value === state.signature && context.revision() === state.revision && context.generation() === state.generation
      && context.unitId() === state.unitId && context.sheetId() === state.sheetId && context.userId() === state.userId && sameView(context.viewport(), state.viewport)
      && !!owner.value && context.canEdit(state.shape, state.preview, owners.value)
  }
  function cancel(clearFocus = false): void {
    const pointerId = gesture.value?.pointerId
    gesture.value = undefined
    siteWarning.value = ''
    if (clearFocus) focused.value = undefined
    if (pointerId !== undefined) context.release(pointerId)
    context.render()
  }
  function start(shape: ShapeRenderInput, control: ShapeEditControl, mode: Gesture['mode'], pointerId?: number, pane?: SheetDrawingPaneLayout): Gesture {
    return { shape, preview: shape, handle: control.handle, signature: signature.value, viewport: { ...context.viewport() }, ...(pane ? { pane } : {}), ...(pointerId === undefined ? {} : { pointerId }),
      revision: context.revision(), generation: context.generation(), unitId: context.unitId(), sheetId: context.sheetId(), userId: context.userId(), selection: context.selection().map(ref => ({ ...ref })), world: { ...control.world }, mode, changed: false }
  }
  function hit(point: { x: number; y: number }): PositionedControl | undefined { return [...positioned.value].reverse().find(control =>
    sheetDrawingPointInPane(point, control.pane.clip) && Math.hypot(point.x - control.point.x, point.y - control.point.y) <= 7) }
  function begin(point: { x: number; y: number }, event: PointerEvent): boolean {
    if (!active || disposed || context.blocked() || event.button !== 0 || gesture.value) return false
    const control = hit(point), shape = owner.value
    if (!shape || !control || !editable.value) return false
    focused.value = shapeEditHandleId(control.handle); error.value = ''
    gesture.value = start(shape, control, 'pointer', event.pointerId, control.pane)
    event.preventDefault(); event.stopPropagation(); context.focus()
    try { context.capture(event.pointerId) } catch (reason) { cancel(); error.value = reason instanceof Error ? reason.message : '无法捕获调整点指针。' }
    context.render(); return true
  }
  function preview(world: { x: number; y: number }, skipBinding: boolean): boolean {
    const state = gesture.value
    if (!state) return false
    if (!current(state)) { cancel(); return true }
    try {
      const next = shapeAtEditHandle(state.shape, state.handle, world, { shapes: owners.value }, { skipBinding, snapDistance: 10 / state.viewport.zoom, eligibleTarget: context.canBind })
      if (!context.canEdit(state.shape, next, owners.value)) throw new Error('没有修改调整点或连接线完整范围的权限。')
      const visiblePoint = state.mode === 'keyboard' ? shapeEditControls(next, { shapes: owners.value }).find(control => shapeEditHandleId(control.handle) === shapeEditHandleId(state.handle))?.world ?? world : world
      gesture.value = { ...state, preview: next, world: visiblePoint, changed: JSON.stringify([next.source, next.shapeData]) !== JSON.stringify([state.shape.source, state.shape.shapeData]) }
      error.value = ''; context.render()
    } catch (reason) { error.value = reason instanceof Error ? reason.message : '调整点更新失败。' }
    return true
  }
  function move(point: { x: number; y: number }, event: PointerEvent): boolean {
    const state = gesture.value
    if (!state || state.mode !== 'pointer' || state.pointerId !== event.pointerId) return false
    preview(sheetDrawingWorldPoint(state.viewport, point, state.pane!), event.altKey)
    event.preventDefault(); event.stopPropagation(); return true
  }
  function commit(): void {
    const state = gesture.value
    if (!state) return
    const ready = current(state) && state.changed && !error.value
    cancel()
    if (!ready) return
    context.command(SHEET_SHAPE_COMMANDS.update, { ...(state.unitId ? { unitId: state.unitId, host: { unitId: state.unitId, sheetId: state.sheetId } } : {}), sheetId: state.sheetId, shapeId: state.shape.id,
      expectedRevision: state.revision, expectedHistoryGeneration: state.generation, expectedSelection: state.selection,
      patch: state.handle.kind === 'adjust' ? { source: state.preview.source } : { shapeData: state.preview.shapeData! } })
  }
  function end(point: { x: number; y: number }, event: PointerEvent): boolean {
    const state = gesture.value
    if (!state || state.mode !== 'pointer' || state.pointerId !== event.pointerId) return false
    event.preventDefault(); event.stopPropagation()
    if (event.type !== 'pointerup' || !current(state)) cancel()
    else { move(point, event); commit() }
    return true
  }
  function keydown(event: KeyboardEvent): boolean {
    if (!active || disposed || !sheetDrawingKeyboardAllowed(event) || context.blocked()) return false
    if (event.key === 'Escape' && (gesture.value || focused.value)) { cancel(true); event.preventDefault(); event.stopPropagation(); return true }
    if (gesture.value?.mode === 'pointer' && ['Tab', 'Enter', 'ArrowLeft', 'ArrowRight', 'ArrowUp', 'ArrowDown'].includes(event.key)) { event.preventDefault(); event.stopPropagation(); return true }
    if (event.key === 'Tab' && editable.value && !event.ctrlKey && !event.metaKey && !event.altKey) {
      if (gesture.value?.mode === 'keyboard') commit()
      const list = controls.value, index = list.findIndex(control => shapeEditHandleId(control.handle) === focused.value), next = index < 0 ? event.shiftKey ? list.length - 1 : 0 : index + (event.shiftKey ? -1 : 1), control = list[next]
      if (!control) { focused.value = undefined; return false }
      focused.value = shapeEditHandleId(control.handle); context.render(); event.preventDefault(); event.stopPropagation(); return true
    }
    const control = controls.value.find(control => shapeEditHandleId(control.handle) === focused.value), shape = owner.value
    if (!control || !shape || !editable.value || event.ctrlKey || event.metaKey || event.altKey) return false
    if (event.key === 'Enter' && gesture.value?.mode === 'keyboard') { commit(); event.preventDefault(); event.stopPropagation(); return true }
    const direction = ({ ArrowLeft: [-1, 0], ArrowRight: [1, 0], ArrowUp: [0, -1], ArrowDown: [0, 1] } as const)[event.key as 'ArrowLeft']
    if (!direction) return false
    if (!gesture.value) { error.value = ''; gesture.value = start(shape, control, 'keyboard') }
    if (gesture.value.mode !== 'keyboard') return false
    const state = gesture.value, step = event.shiftKey ? 10 : 1
    preview({ x: state.world.x + direction[0] * step, y: state.world.y + direction[1] * step }, true)
    event.preventDefault(); event.stopPropagation(); return true
  }
  function keyup(event: KeyboardEvent): boolean {
    if (!gesture.value || gesture.value.mode !== 'keyboard' || !['ArrowLeft', 'ArrowRight', 'ArrowUp', 'ArrowDown'].includes(event.key)) return false
    if (!active || disposed || !sheetDrawingKeyboardAllowed(event) || context.blocked()) { cancel(); return false }
    commit(); event.preventDefault(); event.stopPropagation(); return true
  }
  function preparePointer(): void { if (gesture.value?.mode === 'keyboard') cancel(true); else if (!gesture.value) focused.value = undefined }
  watch(() => owner.value?.id, (id, previous) => { if (id !== previous) cancel(true) }, { flush: 'sync' })
  watch([signature, () => context.revision(), () => context.generation(), () => context.userId(), () => context.blocked(), () => context.unitId(), () => context.sheetId(), () => JSON.stringify(context.viewport())], () => {
    if (gesture.value && !current(gesture.value)) cancel()
    if (!owner.value || context.blocked()) focused.value = undefined
  }, { flush: 'sync' })
  onActivated(() => { active = true })
  onDeactivated(() => { active = false; cancel(true) })
  onUnmounted(() => { disposed = true; active = false; cancel(true) })
  return { commands, focusedLabel, error, siteWarning, begin, move, end, keydown, keyup, hit, cancel, preparePointer, hasGesture: () => !!gesture.value,
    cancelKeyboardPreview: () => { if (gesture.value?.mode === 'keyboard') cancel() },
    controlObstacles: () => positioned.value.map(control => ({ ...control.point, radius: focused.value === shapeEditHandleId(control.handle) ? 10 : 7 })),
    preview: (id: string) => gesture.value?.preview.id === id ? gesture.value.preview : undefined }
}
