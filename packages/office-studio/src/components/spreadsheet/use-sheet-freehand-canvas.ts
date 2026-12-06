import { computed, shallowRef, triggerRef } from 'vue'
import type { DrawCommand } from '../../rendering/contracts.ts'
import type { GridViewport, SpreadsheetGeometry } from '../../rendering/spreadsheet/layout.ts'
import { freehandStrokeGeometry, MAX_FREEHAND_POINTS, type FreehandPoint, type FreehandStyle, type FreehandTool } from '../../features/drawing-groups/freehand-stroke.ts'

interface FreehandCanvasContext {
  tool(): FreehandTool
  style(tool: FreehandStyle['tool']): FreehandStyle | undefined
  geometry(): SpreadsheetGeometry
  viewport(): GridViewport
  currentOwner(): string | undefined
  point(event: PointerEvent): FreehandPoint
  pick(position: FreehandPoint, erased: ReadonlySet<string>): string | undefined
  render(): void
}

type FreehandResult = { stroke: ReturnType<typeof freehandStrokeGeometry>; tool: FreehandStyle['tool'] } | { erased: string[] }
interface FreehandGesture {
  owner: string
  tool: Exclude<FreehandTool, 'select'>
  style?: FreehandStyle
  points: FreehandPoint[]
  erased: Set<string>
  previousErasePoint?: FreehandPoint
}

/** The Sheet owns pointer capture. The gesture keeps only uncommitted data. */
export function useSheetFreehandCanvas(context: FreehandCanvasContext) {
  const gesture = shallowRef<FreehandGesture>()
  const current = () => !!gesture.value && gesture.value.owner === context.currentOwner() && gesture.value.tool === context.tool()
  function world(position: FreehandPoint): FreehandPoint | undefined {
    const geometry = context.geometry(), viewport = context.viewport()
    if (position.x < geometry.headerWidth || position.y < geometry.headerHeight || position.x >= viewport.width || position.y >= viewport.height) return
    const x = geometry.sheetOriginX + (position.x - geometry.headerWidth
      + (position.x >= geometry.headerWidth + geometry.frozenWidth * viewport.zoom ? viewport.scrollLeft : 0)) / viewport.zoom
    const y = geometry.sheetOriginY + (position.y - geometry.headerHeight
      + (position.y >= geometry.headerHeight + geometry.frozenHeight * viewport.zoom ? viewport.scrollTop : 0)) / viewport.zoom
    if (x < 0 || y < 0 || x >= geometry.columns.offset(geometry.columns.count) || y >= geometry.rows.offset(geometry.rows.count)) return
    return { x, y }
  }
  function sample(event: PointerEvent) {
    const state = gesture.value
    if (!state || !current()) return
    const samples = event.getCoalescedEvents?.() ?? []
    for (const pointer of samples.length ? samples : [event]) {
      const position = context.point(pointer), location = world(position)
      if (!location) { state.previousErasePoint = undefined; continue }
      if (state.tool === 'eraser') {
        const previous = state.previousErasePoint ?? position
        const distance = Math.hypot(position.x - previous.x, position.y - previous.y)
        const steps = Math.max(1, Math.min(256, Math.ceil(distance / 5)))
        for (let step = 1; step <= steps && state.erased.size < 4096; step++) {
          const id = context.pick({ x: previous.x + (position.x - previous.x) * step / steps,
            y: previous.y + (position.y - previous.y) * step / steps }, state.erased)
          if (id !== undefined) state.erased.add(id)
        }
        state.previousErasePoint = position
        continue
      }
      const last = state.points.at(-1)
      if (last && Math.hypot(last.x - location.x, last.y - location.y) < 0.5 / context.viewport().zoom) continue
      if (state.points.length === MAX_FREEHAND_POINTS) state.points[MAX_FREEHAND_POINTS - 1] = location
      else state.points.push(location)
    }
    triggerRef(gesture)
    context.render()
  }
  function begin(event: PointerEvent): boolean {
    const owner = context.currentOwner(), tool = context.tool()
    if (!owner || tool === 'select' || !world(context.point(event))) return false
    const style = tool === 'eraser' ? undefined : context.style(tool)
    if (tool !== 'eraser' && !style) return false
    gesture.value = { owner, tool, style, points: [], erased: new Set() }
    sample(event)
    return true
  }
  function cancel(): void {
    if (!gesture.value) return
    gesture.value = undefined
    context.render()
  }
  function finish(event: PointerEvent): FreehandResult | undefined {
    if (event.type === 'pointerup') sample(event)
    const state = gesture.value
    const valid = event.type === 'pointerup' && current()
    cancel()
    if (!valid || !state) return
    if (state.tool === 'eraser') return state.erased.size ? { erased: [...state.erased] } : undefined
    if (!state.style || !state.points.length) return
    return { stroke: freehandStrokeGeometry(state.points, state.style), tool: state.tool }
  }
  const erased = computed<ReadonlySet<string> | undefined>(() => current() ? gesture.value?.erased : undefined)
  const commands = computed<DrawCommand[]>(() => {
    const state = gesture.value, result: DrawCommand[] = []
    if (!state?.style || !current() || !state.points.length) return result
    const { color, tool, width } = state.style, geometry = context.geometry(), viewport = context.viewport()
    const strokeColor = tool === 'highlighter' ? color + '61' : color
    for (const pane of geometry.panes(viewport)) {
      if (!pane.clip.width || !pane.clip.height) continue
      const frozenX = geometry.frozenWidth > 0 && pane.clip.x === geometry.headerWidth
      const frozenY = geometry.frozenHeight > 0 && pane.clip.y === geometry.headerHeight
      const x = geometry.headerWidth - geometry.sheetOriginX * viewport.zoom - (frozenX ? 0 : viewport.scrollLeft)
      const y = geometry.headerHeight - geometry.sheetOriginY * viewport.zoom - (frozenY ? 0 : viewport.scrollTop)
      for (let index = 0; index < Math.max(1, state.points.length - 1); index++) {
        const first = state.points[index]!, second = state.points[index + 1] ?? { x: first.x + 0.01, y: first.y }
        result.push({ kind: 'line', x1: x + first.x * viewport.zoom, y1: y + first.y * viewport.zoom,
          x2: x + second.x * viewport.zoom, y2: y + second.y * viewport.zoom, color: strokeColor,
          width: width * viewport.zoom, lineCap: 'round', clip: pane.clip })
      }
    }
    return result
  })
  return { begin, sample, finish, cancel, commands, erased, current, inProgress: () => gesture.value !== undefined }
}
