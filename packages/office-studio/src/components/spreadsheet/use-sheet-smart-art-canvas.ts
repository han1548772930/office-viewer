import { computed, nextTick, onActivated, onDeactivated, onUnmounted, ref, shallowRef, watch } from 'vue'
import type { ShapeRenderInput, SheetShapeData } from '../../domain/sheet-shapes.ts'
import type { SheetDrawingRef } from '../../domain/sheet-drawings.ts'
import type { GridViewport, SpreadsheetGeometry } from '../../rendering/spreadsheet/layout.ts'
import type { DrawCommand } from '../../rendering/contracts.ts'
import { editorOutlineCommands } from '../../rendering/editor-outline.ts'
import { drawingAffineFrame, drawingAffinePoint, invertDrawingAffine, multiplyDrawingAffine } from '../../domain/drawing-affine.ts'
import { sheetSmartArtPresentationShapes } from '../../features/sheet-shapes/sheet-smart-art-presentation.ts'
import { sheetShapeCanvasPath } from '../../features/sheet-shapes/sheet-shape-geometry.ts'
import { shapeAtEditHandle, shapeEditControls, type ShapeEditHandle } from '../../features/sheet-shapes/shape-edit-handles.ts'
import { sheetShapeConnectorGeometry } from '../../features/sheet-shapes/sheet-shape-connectors.ts'
import { applySheetSmartArtOperation, type SheetSmartArtOperation } from '../../features/sheet-shapes/sheet-smart-art.ts'
import { sheetDrawingGestureFrame, sheetDrawingPaneLayouts, sheetDrawingWorldPoint, hitSheetDrawingFrame, type SheetDrawingPaneLayout, type SheetDrawingHandle } from '../../features/sheet-drawings/sheet-drawing-viewport.ts'
import { SHEET_SHAPE_COMMANDS, type SheetShapeCommandInput } from '../../api/sheet-shape-commands.ts'
import { editSheetShapeText } from '../../features/sheet-shapes/sheet-shape-text-edit.ts'
import { sheetSmartArtThemeFromShape } from '../../features/sheet-shapes/sheet-smart-art-theme.ts'
import { sheetDrawingKeyboardAllowed } from '../../features/sheet-drawings/sheet-drawing-keyboard.ts'

interface Context {
  unitId(): string | undefined; sheetId(): string; parents(): readonly ShapeRenderInput[]; selection(): readonly SheetDrawingRef[]; geometry(): SpreadsheetGeometry; viewport(): GridViewport
  revision(): number | undefined; generation(): number | undefined; userId(): string; blocked(): boolean; color(): string; background(): string
  canEdit(parent: ShapeRenderInput, next: ShapeRenderInput, owners: readonly ShapeRenderInput[]): boolean
  select(id: string): void; command(id: string, input: SheetShapeCommandInput): void; focus(): void; capture(id: number): void; release(id: number): void; render(): void
}
interface Owner { parent: ShapeRenderInput; signature: string; revision?: number; generation?: number; unitId?: string; sheetId: string; userId: string; selection: SheetDrawingRef[]; viewport: GridViewport }
interface Gesture extends Owner { child: ShapeRenderInput; presentationId: string; preview: ShapeRenderInput; start: { x: number; y: number }; pane: SheetDrawingPaneLayout; pointerId?: number; handle?: SheetDrawingHandle; adjustment?: ShapeEditHandle; operation?: SheetSmartArtOperation; mode: 'pointer' | 'keyboard' }
interface TextEdit extends Owner { id: string; text: string }
const within = (point: { x: number; y: number }, rect: { x: number; y: number; width: number; height: number }) => point.x >= rect.x && point.x <= rect.x + rect.width && point.y >= rect.y && point.y <= rect.y + rect.height
export function useSheetSmartArtCanvas(context: Context) {
  const parentId = ref<string>(), childId = ref<string>(), gesture = shallowRef<Gesture>(), textEdit = shallowRef<TextEdit>(), draft = ref(''), composing = ref(false), error = ref(''), textInput = ref<{ focus(): void }>()
  let active = true, disposed = false, textBlurPending = false
  let hitContext: CanvasRenderingContext2D | null | undefined
  const releaseHitContext = () => { if (hitContext) hitContext.canvas.width = hitContext.canvas.height = 1; hitContext = undefined }
  const selectedParent = computed(() => { const selection = context.selection(); return selection.length === 1 && selection[0]?.kind === 'shape' ? context.parents().find(shape => shape.id === selection[0]!.id && shape.shapeData?.smartArt) : undefined }),
    parent = computed(() => selectedParent.value?.id === parentId.value ? selectedParent.value : undefined), presentation = computed(() => childId.value ? parent.value?.shapeData?.smartArt?.presentationShapes[childId.value] : undefined),
    children = computed(() => parent.value ? sheetSmartArtPresentationShapes(parent.value, parent.value.shapeData!.smartArt!.presentationOrder) : []),
    selectedChild = computed(() => gesture.value?.preview ?? children.value.find(child => child.id === childId.value)), editable = computed(() => !!parent.value && !context.blocked() && context.canEdit(parent.value, parent.value, context.parents())),
    layouts = computed(() => selectedChild.value ? sheetDrawingPaneLayouts(context.geometry(), context.viewport(), selectedChild.value.geometry, true) : []),
    adjustments = computed(() => selectedChild.value ? shapeEditControls(selectedChild.value, { shapes: children.value }) : []),
    menuPosition = computed(() => { const pane = layouts.value[0], view = context.viewport(); return pane && !textEdit.value ? { left: Math.max(context.geometry().headerWidth, Math.min(view.width - 330, pane.bounds.x)), top: Math.max(context.geometry().headerHeight, Math.min(view.height - 36, pane.bounds.y - 34)) } : undefined }),
    commands = computed<DrawCommand[]>(() => layouts.value.flatMap(layout => {
      const corners = [layout.handles.nw, layout.handles.ne, layout.handles.se, layout.handles.sw]
      const result: DrawCommand[] = editorOutlineCommands(corners, context.color(), 1.5, layout.clip)
      if (editable.value) for (const point of Object.values(layout.handles)) result.push({ kind: 'rect', x: point.x - 3, y: point.y - 3, width: 6, height: 6, fill: context.background(), stroke: context.color(), strokeWidth: 1, pixelSnap: true, clip: layout.clip })
      const view = context.viewport(), grid = context.geometry()
      if (editable.value) for (const control of adjustments.value) { const x = grid.headerWidth + control.world.x * view.zoom - (layout.frozenX ? 0 : view.scrollLeft), y = grid.headerHeight + control.world.y * view.zoom - (layout.frozenY ? 0 : view.scrollTop); if (within({ x, y }, layout.clip)) result.push({ kind: 'rect', x: x - 4, y: y - 4, width: 8, height: 8, fill: context.color(), stroke: context.background(), strokeWidth: 1, pixelSnap: true, clip: layout.clip }) }
      return result
    }))
  const capture = (): Owner | undefined => parent.value ? { parent: parent.value, signature: JSON.stringify(context.parents()), revision: context.revision(), generation: context.generation(), unitId: context.unitId(), sheetId: context.sheetId(), userId: context.userId(), selection: context.selection().map(ref => ({ ...ref })), viewport: { ...context.viewport() } } : undefined
  const current = (owner: Owner) => active && !disposed && !context.blocked() && owner.unitId === context.unitId() && owner.sheetId === context.sheetId() && owner.userId === context.userId() && owner.revision === context.revision() && owner.generation === context.generation() && owner.signature === JSON.stringify(context.parents()) && JSON.stringify(owner.selection) === JSON.stringify(context.selection()) && JSON.stringify(owner.viewport) === JSON.stringify(context.viewport())
  function cancel(exit = false) { const pointerId = gesture.value?.pointerId; gesture.value = undefined; textEdit.value = undefined; composing.value = false; textBlurPending = false; if (pointerId !== undefined) context.release(pointerId); if (exit) { parentId.value = undefined; childId.value = undefined }; context.render() }
  function hit(world: { x: number; y: number }): ShapeRenderInput | undefined {
    const target = hitContext ??= document.createElement('canvas').getContext('2d'); if (!target) return
    for (let index = children.value.length - 1; index >= 0; index--) {
      const child = children.value[index]!
      const point = drawingAffinePoint(invertDrawingAffine(child.geometry.matrix), world.x, world.y), data = child.shapeData, geometry = sheetShapeConnectorGeometry(child, { shapes: children.value })
      if (data?.text?.geometry) { const text = data.text.geometry, local = drawingAffinePoint(invertDrawingAffine(text.matrix), point.x, point.y); if (local.x >= 0 && local.y >= 0 && local.x <= text.width && local.y <= text.height) return child }
      if (data?.text?.text && point.x >= 0 && point.y >= 0 && point.x <= child.geometry.width && point.y <= child.geometry.height) return child
      for (const path of geometry?.paths ?? []) { const shape = sheetShapeCanvasPath(path.commands); target.lineWidth = Math.max(8, data?.stroke?.width ?? 1); if (path.fill !== 'none' && data?.fill?.kind !== 'none' && target.isPointInPath(shape, point.x, point.y, path.fill === 'evenodd' ? 'evenodd' : 'nonzero') || path.stroke && target.isPointInStroke(shape, point.x, point.y)) return child }
    }
  }
  function enter(id: string, position: { x: number; y: number }): boolean {
    const owner = context.parents().find(shape => shape.id === id && shape.shapeData?.smartArt); if (!owner) return false
    parentId.value = id; context.select(id)
    const panes = sheetDrawingPaneLayouts(context.geometry(), context.viewport(), owner.geometry, true), pane = panes.find(pane => within(position, pane.clip)), candidate = pane ? hit(sheetDrawingWorldPoint(context.viewport(), position, pane)) : undefined
    childId.value = candidate?.id ?? owner.shapeData!.smartArt!.presentationOrder[0]; context.focus(); context.render(); return true
  }
  function localOperation(owner: Owner, child: ShapeRenderInput, next: ShapeRenderInput): SheetSmartArtOperation {
    const smart = owner.parent.shapeData!.smartArt!, projection = multiplyDrawingAffine(owner.parent.geometry.matrix, { a: owner.parent.geometry.width / smart.viewport.width, b: 0, c: 0, d: owner.parent.geometry.height / smart.viewport.height, e: 0, f: 0 }), matrix = multiplyDrawingAffine(invertDrawingAffine(projection), next.geometry.matrix), geometry = { width: next.geometry.width, height: next.geometry.height, matrix }, frame = drawingAffineFrame(geometry), original = smart.presentationShapes[child.id]!, source = next.source.kind === 'custom' ? { preset: 'none', geometry: next.source.geometry, ...(next.source.adjustments ? { adjustments: next.source.adjustments } : {}) } : next.source.kind === 'preset' ? { preset: next.source.preset, ...(next.source.adjustments ? { adjustments: next.source.adjustments } : {}) } : original.source
    return { kind: 'presentation', id: child.id, update: { geometry: { ...frame, width: geometry.width, height: geometry.height, matrix }, source, ...(next.shapeData ? { data: next.shapeData } : {}) } }
  }
  function submit(owner: Owner, operation: SheetSmartArtOperation): boolean {
    if (!current(owner)) { cancel(); return false }
    const candidate: ShapeRenderInput = { ...owner.parent, shapeData: { ...owner.parent.shapeData!, smartArt: applySheetSmartArtOperation(owner.parent.shapeData!.smartArt!, operation,{userId:owner.userId,theme:sheetSmartArtThemeFromShape(owner.parent)}) } }
    if (!context.canEdit(owner.parent, candidate, context.parents())) { error.value = '没有修改SmartArt完整范围的权限。'; return false }
    context.command(SHEET_SHAPE_COMMANDS.smartArt, { shapeId: owner.parent.id, sheetId: owner.sheetId, ...(owner.unitId ? { unitId: owner.unitId, host: { unitId: owner.unitId, sheetId: owner.sheetId } } : {}), expectedRevision: owner.revision, expectedHistoryGeneration: owner.generation, expectedSelection: owner.selection, smartArtOperations: [operation] })
    return true
  }
  function begin(position: { x: number; y: number }, event: PointerEvent): boolean {
    if (!parent.value || !active || disposed || context.blocked() || textEdit.value || event.button !== 0) return false
    if(gesture.value?.mode==='keyboard')cancel()
    const control = hitSheetDrawingFrame(layouts.value, position, editable.value), owner = capture(), pane = control?.layout ?? sheetDrawingPaneLayouts(context.geometry(), context.viewport(), parent.value.geometry, true).find(pane => within(position, pane.clip)); if (!owner || !pane) return false
    const world = sheetDrawingWorldPoint(context.viewport(), position, pane), selected = control?.handle ? selectedChild.value : hit(world) ?? (control ? selectedChild.value : undefined)
    if (!selected) { cancel(true); return false }
    childId.value = selected.id; event.preventDefault(); event.stopPropagation(); context.focus()
    if (editable.value) {
      const adjustment = shapeEditControls(selected, { shapes: children.value }).find(control => Math.hypot(control.world.x - world.x, control.world.y - world.y) <= 7 / context.viewport().zoom)?.handle
      gesture.value = { ...owner, child: selected, preview: selected, presentationId: selected.id, start: world, pane, pointerId: event.pointerId, ...(adjustment ? { adjustment } : control?.handle ? { handle: control.handle } : {}), mode: 'pointer' }; context.capture(event.pointerId)
    }
    context.render(); return true
  }
  function move(position: { x: number; y: number }, event: PointerEvent): boolean {
    const state = gesture.value; if (!state || state.pointerId !== event.pointerId || state.mode !== 'pointer') return false
    if (!current(state)) { cancel(); return true }
    try {
      const world = sheetDrawingWorldPoint(state.viewport, position, state.pane), next = state.adjustment ? shapeAtEditHandle(state.child, state.adjustment, world, { shapes: children.value }, { skipBinding: event.altKey, snapDistance: 8 / state.viewport.zoom }) : { ...state.child, geometry: sheetDrawingGestureFrame(state.child.geometry, state.start, world, state.handle, event) }, operation = localOperation(state, state.child, next), candidate = { ...state.parent, shapeData: { ...state.parent.shapeData!, smartArt: applySheetSmartArtOperation(state.parent.shapeData!.smartArt!, operation,{userId:state.userId,theme:sheetSmartArtThemeFromShape(state.parent)}) } }
      if (!context.canEdit(state.parent, candidate, context.parents())) throw new Error('没有修改SmartArt完整范围的权限。')
      gesture.value = { ...state, preview: next, operation }; error.value = ''; context.render()
    } catch (reason) { error.value = reason instanceof Error ? reason.message : 'SmartArt编辑失败。' }
    event.preventDefault(); return true
  }
  function end(position: { x: number; y: number }, event: PointerEvent): boolean {
    const state = gesture.value; if (!state || state.pointerId !== event.pointerId) return false
    if (event.type !== 'pointerup' || !current(state)) { cancel(); return true }
    move(position, event); const result = gesture.value; gesture.value = undefined; context.release(event.pointerId)
    if (result?.operation && !error.value && JSON.stringify(result.preview) !== JSON.stringify(result.child)) submit(result, result.operation)
    context.render(); return true
  }
  const contentPreview = (id: string): ShapeRenderInput | undefined => { const state = gesture.value; return state?.parent.id === id && state.operation ? { ...state.parent, shapeData: { ...state.parent.shapeData!, smartArt: applySheetSmartArtOperation(state.parent.shapeData!.smartArt!, state.operation,{userId:state.userId,theme:sheetSmartArtThemeFromShape(state.parent)}) } } : undefined }
  function openText() {
    const owner = capture(), value = presentation.value
    if (!owner || !value || !editable.value || value.role === 'image' || value.role === 'connector' || composing.value) return
    textBlurPending = false; draft.value = value.data.text?.text ?? ''; textEdit.value = { ...owner, id: value.id, text: draft.value }
    const session = textEdit.value; void nextTick(() => { if (textEdit.value === session && current(session)) textInput.value?.focus() })
  }
  function confirmText() {
    const owner = textEdit.value, value = owner?.parent.shapeData?.smartArt?.presentationShapes[owner.id]
    if (!owner || !value || composing.value) return
    if (!current(owner)) { cancel(); return }
    try {
      if (draft.value !== owner.text && !submit(owner, { kind: 'presentationText', id: owner.id, text: editSheetShapeText(value.data.text ?? { text: '' }, draft.value, owner.userId) })) return
      textEdit.value = undefined; textBlurPending = false; error.value = ''; context.focus()
    } catch (reason) { error.value = reason instanceof Error ? reason.message : 'SmartArt文字提交失败。' }
  }
  function blurText() { if (!textEdit.value) return; if (composing.value) textBlurPending = true; else confirmText() }
  function composition(value: boolean) {
    composing.value = value
    if (!value && textBlurPending) { const session = textEdit.value; void nextTick(() => { if (session && session === textEdit.value && !composing.value) confirmText() }) }
  }
  function focusOut() { if (textEdit.value) blurText(); else cancel() }
  const textStyle = computed(() => {
    const owner = textEdit.value, child = selectedChild.value, pane = layouts.value[0]; if (!owner || !child || !pane) return undefined
    const geometry = child.shapeData?.text?.geometry, frame = geometry ? { ...geometry, matrix: multiplyDrawingAffine(child.geometry.matrix, geometry.matrix) } : child.geometry, m = frame.matrix, view = context.viewport(), grid = context.geometry()
    return { left: '0px', top: '0px', width: `${Math.max(24, frame.width)}px`, height: `${Math.max(20, frame.height)}px`, transformOrigin: '0 0', transform: `matrix(${m.a * view.zoom},${m.b * view.zoom},${m.c * view.zoom},${m.d * view.zoom},${grid.headerWidth + m.e * view.zoom - (pane.frozenX ? 0 : view.scrollLeft) - pane.clip.x},${grid.headerHeight + m.f * view.zoom - (pane.frozenY ? 0 : view.scrollTop) - pane.clip.y})` }
  })
  const textClip = computed(() => { const pane = layouts.value[0]; return pane ? { left: `${pane.clip.x}px`, top: `${pane.clip.y}px`, width: `${pane.clip.width}px`, height: `${pane.clip.height}px` } : undefined })
  function setTextInput(value: unknown) { if (value && typeof value === 'object' && 'focus' in value && typeof value.focus === 'function') { const focus = value.focus; textInput.value = { focus: () => focus.call(value) } } else textInput.value = undefined }
  function patch(data: Partial<SheetShapeData>) { const owner = capture(), value = presentation.value; if (owner && value && editable.value) submit(owner, { kind: 'presentation', id: value.id, update: { data: { ...value.data, ...data } } }) }
  function keydown(event: KeyboardEvent): boolean {
    if (!active || disposed || !parent.value || event.defaultPrevented || event.isComposing || event.keyCode === 229 || composing.value || context.blocked()
      || !textEdit.value && !sheetDrawingKeyboardAllowed(event)) return false
    if (textEdit.value) { if (event.key === 'Escape') { textEdit.value = undefined; context.focus() } else if (event.key === 'Enter' && (event.ctrlKey || event.metaKey)) confirmText(); else return false }
    else if (event.key === 'Escape') { if (gesture.value) cancel(); else cancel(true) }
    else if ((event.key === 'Enter' || event.key === 'F2') && !event.ctrlKey && !event.metaKey && !event.altKey) { if(gesture.value?.mode==='keyboard')cancel();openText() }
    else if (event.key === 'Tab' && !event.ctrlKey && !event.metaKey && !event.altKey) { if(gesture.value?.mode==='keyboard')cancel();const order = parent.value.shapeData!.smartArt!.presentationOrder, index = order.indexOf(childId.value ?? ''), offset = event.shiftKey ? -1 : 1; childId.value = order.length ? order[(index + offset + order.length) % order.length] : undefined }
    else if (['ArrowLeft', 'ArrowRight', 'ArrowUp', 'ArrowDown'].includes(event.key) && !event.ctrlKey && !event.metaKey && !event.altKey && editable.value) {
      const child = selectedChild.value, owner = capture(), pane=layouts.value[0]; if (!child || !owner || !pane) return false
      const state=gesture.value??{...owner,child,presentationId:child.id,preview:child,start:{x:0,y:0},pane,mode:'keyboard' as const};if(state.mode!=='keyboard'||!current(state))return false
      const step = event.shiftKey ? 10 : 1, next = { ...child, geometry: { ...child.geometry, matrix: { ...child.geometry.matrix, e: child.geometry.matrix.e + (event.key === 'ArrowLeft' ? -step : event.key === 'ArrowRight' ? step : 0), f: child.geometry.matrix.f + (event.key === 'ArrowUp' ? -step : event.key === 'ArrowDown' ? step : 0) } } },operation=localOperation(state,state.child,next),candidate={...state.parent,shapeData:{...state.parent.shapeData!,smartArt:applySheetSmartArtOperation(state.parent.shapeData!.smartArt!,operation,{userId:state.userId,theme:sheetSmartArtThemeFromShape(state.parent)})}}
      if(context.canEdit(state.parent,candidate,context.parents())){gesture.value={...state,preview:next,operation};error.value=''}else error.value='没有修改SmartArt完整范围的权限。'
    } else return false
    event.preventDefault(); event.stopPropagation(); context.render(); return true
  }
  function keyup(event: KeyboardEvent): boolean {
    const state = gesture.value
    if (!state || state.mode !== 'keyboard' || !['ArrowLeft', 'ArrowRight', 'ArrowUp', 'ArrowDown'].includes(event.key)) return false
    if (!active || disposed || composing.value || context.blocked() || !sheetDrawingKeyboardAllowed(event)) { cancel(); return false }
    gesture.value = undefined
    if (state.operation && !error.value && JSON.stringify(state.preview) !== JSON.stringify(state.child)) submit(state, state.operation)
    event.preventDefault(); event.stopPropagation(); context.render(); return true
  }
  watch([() => context.selection(), context.unitId, context.sheetId, context.userId], (next, before) => { if (!parent.value || next[1] !== before[1] || next[2] !== before[2] || next[3] !== before[3]) cancel(true) }, { deep: true })
  watch([context.revision, context.generation, () => JSON.stringify(context.parents()), () => JSON.stringify(context.viewport())], () => { if (gesture.value && !current(gesture.value) || textEdit.value && !current(textEdit.value)) cancel() })
  onActivated(() => { active = true }); onDeactivated(() => { active = false; cancel(true); releaseHitContext() }); onUnmounted(() => { disposed = true; cancel(true); releaseHitContext() })
  return { parent, presentation, selectedChild, childId, editable, commands, menuPosition, error, textEdit, draft, composing, textStyle, textClip, setTextInput, enter, begin, move, end, keydown, keyup, cancel, openText, confirmText, blurText, composition, focusOut, patch, contentPreview, hasGesture: () => !!gesture.value,
    cancelKeyboardPreview: () => { if (gesture.value?.mode === 'keyboard') cancel() } }
}
