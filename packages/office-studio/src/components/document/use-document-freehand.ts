import { onBeforeUnmount, shallowRef } from 'vue'
import type { DocumentModel } from '../../domain/model'
import type { ImageCommand, RenderRect } from '../../rendering/contracts'
import { MAX_FREEHAND_POINTS, isFreehandGeometry, type FreehandPoint, type FreehandStyle, type FreehandTool } from '../../features/drawing-groups/freehand-stroke'
import type { DocumentCommand } from '../../features/document/commands/document-commands'
import { assertDocumentShapeEditable } from '../../features/document/commands/document-shape-commands'
import { documentFreehandStrokeCommand, documentFreehandTouches } from '../../features/document/controllers/document-freehand'
import { documentDrawingCanvasRequest, type DocumentDrawingCanvasRequest } from '../../features/document/controllers/document-drawing-canvas'
import type { LayoutPage } from '../../features/document/layout/document-layout-types'
import type { DocumentLayoutShape } from '../../features/document/layout/document-shape-layout'
import { sameDocumentBlockHost, type DocumentAuxiliaryBlockHost } from '../../features/document/model/document-block-host'
import { sameDocumentInputLocation, type DocumentInputSession } from '../../features/document/model/document-input-session'
import type { DocumentPoint, DocumentSelection } from '../../features/document/model/document-model'
import type { DocumentPermissionContext } from '../../features/document/permissions/document-permissions'

interface FreehandReservation {
  source: DocumentModel
  selection: DocumentSelection
  host?: DocumentAuxiliaryBlockHost
  session?: DocumentInputSession
  page: LayoutPage
  pointerId: number
}
type FreehandGesture = FreehandReservation & (
  | { mode: 'draw'; anchor: DocumentPoint; style: FreehandStyle; points: FreehandPoint[] }
  | { mode: 'erase'; point: FreehandPoint; candidates: DocumentLayoutShape[]; picked: Set<string>; denied: Set<string> }
)

interface FreehandEnvironment {
  source(): DocumentModel
  scoped(): DocumentModel
  selection(): DocumentSelection
  host(): DocumentAuxiliaryBlockHost | undefined
  session(): DocumentInputSession | undefined
  active(): boolean
  coordinates(event: PointerEvent): FreehandPoint | undefined
  element(): HTMLDivElement | null
  drawings(): DocumentLayoutShape[]
  physicalPage(index: number): LayoutPage | undefined
  permission(): DocumentPermissionContext
  requestDraw(): void
  commit(request: DocumentDrawingCanvasRequest): void
}

/** Owns pointer input for one workbench instance. A gesture has one checked
 * anchor, one physical page and one command at release. */
export function useDocumentFreehand(environment: FreehandEnvironment) {
  const gesture = shallowRef<FreehandGesture>()
  let previewCanvas: HTMLCanvasElement | undefined, previewVersion = 0
  function cancel() {
    const current = gesture.value, element = environment.element()
    if (!current) return
    gesture.value = undefined
    if (element?.hasPointerCapture(current.pointerId)) element.releasePointerCapture(current.pointerId)
    environment.requestDraw()
  }
  function start(event: PointerEvent, point: FreehandPoint, page: LayoutPage, tool: Exclude<FreehandTool, 'select'>,
    anchor?: DocumentPoint, style?: FreehandStyle): boolean {
    const element = environment.element()
    if (!element || !environment.active() || gesture.value) return false
    const reserved = documentDrawingCanvasRequest(environment.source(), environment.selection(),
      { id: 'doc.command.remove-shapes', shapeIds: [] }, environment.host(), environment.session())
    const { command: _command, ...target } = reserved
    const reservation = { ...target, page, pointerId: event.pointerId }
    if (tool === 'eraser') {
      const candidates = environment.drawings().filter(item => item.shape.selectable !== false
        && sameDocumentBlockHost(item.host, reservation.host) && item.page === page.index && isFreehandGeometry(item.shape.source))
      const erase: FreehandGesture = { ...reservation, mode: 'erase', point, candidates, picked: new Set(), denied: new Set() }
      sweep(erase, point)
      gesture.value = erase
    } else {
      if (!anchor || !style) return false
      gesture.value = { ...reservation, mode: 'draw', anchor, style: { ...style }, points: [point] }
    }
    element.setPointerCapture(event.pointerId)
    event.preventDefault()
    environment.requestDraw()
    return true
  }
  function current(owned: FreehandGesture): boolean {
    if (!environment.active() || environment.source() !== owned.source || !sameDocumentBlockHost(owned.host, environment.host())
      || JSON.stringify(environment.selection()) !== JSON.stringify(owned.selection)) return false
    const page = environment.physicalPage(owned.page.index)
    if (!page || page.x !== owned.page.x || page.y !== owned.page.y || page.width !== owned.page.width || page.height !== owned.page.height) return false
    const currentSession = environment.session()
    return !owned.session && !currentSession || !!owned.session?.valid && !!currentSession?.valid
      && owned.session.generation === currentSession.generation && owned.session.modelRevision === currentSession.modelRevision
      && sameDocumentInputLocation(owned.session.location, currentSession.location)
  }
  function sweep(owned: Extract<FreehandGesture, { mode: 'erase' }>, point: FreehandPoint) {
    for (const candidate of owned.candidates) {
      const id = candidate.shape.id
      if (owned.picked.has(id) || owned.denied.has(id) || !documentFreehandTouches(candidate, owned.point, point, 5)) continue
      try {
        assertDocumentShapeEditable(environment.scoped(), id, environment.permission())
        owned.picked.add(id)
      } catch { owned.denied.add(id) }
    }
    owned.point = point
  }
  function move(event: PointerEvent): boolean {
    const owned = gesture.value
    if (!owned || owned.pointerId !== event.pointerId) return false
    if (!current(owned)) { cancel(); return true }
    const raw = environment.coordinates(event)
    if (!raw) return true
    const { page } = owned
    const point = { x: Math.max(page.x, Math.min(page.x + page.width, raw.x)),
      y: Math.max(page.y, Math.min(page.y + page.height, raw.y)) }
    if (owned.mode === 'erase') sweep(owned, point)
    else if (Math.hypot(point.x - owned.points.at(-1)!.x, point.y - owned.points.at(-1)!.y) >= 0.25) {
      if (owned.points.length >= MAX_FREEHAND_POINTS) {
        owned.points = owned.points.filter((_point, index) => index % 2 === 0 || index === owned.points.length - 1)
      }
      owned.points.push(point)
    }
    event.preventDefault()
    environment.requestDraw()
    return true
  }
  function end(event: PointerEvent): boolean {
    const owned = gesture.value
    if (!owned || owned.pointerId !== event.pointerId) return false
    if (event.type !== 'pointerup' || !current(owned)) { cancel(); return true }
    move(event)
    if (gesture.value !== owned) return true
    cancel()
    let command: DocumentCommand
    if (owned.mode === 'draw') command = documentFreehandStrokeCommand(owned.points, owned.style, owned.page, owned.anchor)
    else {
      if (!owned.picked.size) return true
      command = { id: 'doc.command.remove-shapes', shapeIds: [...owned.picked] }
    }
    environment.commit(documentDrawingCanvasRequest(owned.source, owned.selection, command, owned.host, owned.session))
    return true
  }
  function preview(scale: number, offset: FreehandPoint): ImageCommand | undefined {
    const owned = gesture.value
    if (owned?.mode !== 'draw') return
    const { points, style, page } = owned
    const radius = style.width / 2
    let left = Infinity, right = -Infinity, top = Infinity, bottom = -Infinity
    for (const point of points) {
      left = Math.min(left, point.x); right = Math.max(right, point.x); top = Math.min(top, point.y); bottom = Math.max(bottom, point.y)
    }
    left -= radius; top -= radius
    const width = right - left + radius, height = bottom - top + radius, element = environment.element()
    if (!element) return
    const density = Math.min(Math.max(1, scale * (element.ownerDocument.defaultView?.devicePixelRatio ?? 1)), 2048 / Math.max(width, height))
    const canvas = previewCanvas ??= element.ownerDocument.createElement('canvas')
    canvas.width = Math.max(1, Math.ceil(width * density)); canvas.height = Math.max(1, Math.ceil(height * density))
    const context = canvas.getContext('2d')
    if (!context) return
    context.setTransform(canvas.width / width, 0, 0, canvas.height / height, 0, 0)
    context.beginPath()
    context.moveTo(points[0]!.x - left, points[0]!.y - top)
    if (points.length === 1) context.lineTo(points[0]!.x - left + 0.01, points[0]!.y - top)
    else for (const point of points.slice(1)) context.lineTo(point.x - left, point.y - top)
    context.strokeStyle = style.color; context.globalAlpha = style.tool === 'highlighter' ? 0.38 : 1
    context.lineWidth = style.width; context.lineCap = 'round'; context.lineJoin = 'round'; context.stroke()
    const rectangle = (value: RenderRect): RenderRect => ({ x: value.x * scale + offset.x, y: value.y * scale + offset.y,
      width: value.width * scale, height: value.height * scale })
    return { kind: 'image', source: canvas, sourceVersion: ++previewVersion,
      ...rectangle({ x: left, y: top, width, height }), clip: rectangle(page) }
  }
  onBeforeUnmount(() => {
    cancel()
    if (previewCanvas) previewCanvas.width = previewCanvas.height = 1
    previewCanvas = undefined
  })
  return { start, move, end, cancel, preview }
}
