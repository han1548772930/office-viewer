import { onBeforeUnmount, shallowRef } from 'vue'
import type { PdfContentObject, PdfContentObjectInput } from '../../api/pdf-facade.ts'
import type { PdfTableCellPosition } from '../../features/pdf/pdf-table-structure.ts'
import { hitContentObject, movedObjectBounds, objectDrawBounds, objectHandleAt, pdfResizeCursor, tableCellAtPoint, type PdfObjectBounds, type PdfObjectHandle, type PdfObjectTool } from './pdf-content-interaction.ts'
import type { PdfPagePoint } from './pdf-text-selection.ts'

export interface PdfObjectPreview { bounds: PdfObjectBounds; kind: PdfContentObject['kind']; angle: number; flipX: boolean; moving: boolean }

export function usePdfObjectPointer(options: {
  tool: () => PdfObjectTool | null | undefined
  transformLocked: () => boolean
  objects: () => readonly PdfContentObject[]
  selected: () => PdfContentObject | undefined
  revision: () => number
  rotation: () => number
  width: () => number
  height: () => number
  select: (id: string, openPanel: boolean, cell?: PdfTableCellPosition) => boolean | void
  create: (input: PdfContentObjectInput, revision: number) => void
  transform: (id: string, bounds: PdfObjectBounds, revision: number) => void
}) {
  interface Gesture {
    element: HTMLElement; pointerId: number; revision: number; origin: PdfPagePoint; point: PdfPagePoint
    tool: PdfObjectTool; width: number; height: number; object?: PdfContentObject; handle?: PdfObjectHandle; frame?: number
  }
  const preview = shallowRef<PdfObjectPreview>()
  const cursor = shallowRef<string>()
  let gesture: Gesture | undefined

  function cancel(pointerId?: number): void {
    const before = gesture
    if (pointerId !== undefined && before?.pointerId !== pointerId) return
    cursor.value = undefined
    gesture = undefined
    preview.value = undefined
    if (!before) return
    if (before.frame !== undefined) cancelAnimationFrame(before.frame)
    if (before.element.hasPointerCapture(before.pointerId)) before.element.releasePointerCapture(before.pointerId)
  }

  function start(event: PointerEvent, element: HTMLElement, origin: PdfPagePoint): boolean {
    const tool = options.tool()
    if (!tool) return false
    cancel()
    event.preventDefault()
    const width = options.width(), height = options.height(), selected = options.selected()
    let object: PdfContentObject | undefined, handle: PdfObjectHandle | undefined
    if (tool === 'select-object') {
      handle = !options.transformLocked() && selected ? objectHandleAt(selected.bounds, origin, width, height, selected.angle) : undefined
      object = handle ? selected : hitContentObject(options.objects(), origin, width, height, options.rotation())
      if (options.select(object?.id ?? '', false) === false) return true
      if (object) object = options.objects().find(candidate => candidate.id === object!.id)
      if (!object) return true
    }
    gesture = { element, pointerId: event.pointerId, revision: options.revision(), origin, point: origin, tool, width, height, object, handle }
    cursor.value = object ? (handle ? pdfResizeCursor(handle, object.angle) : options.transformLocked() ? 'pointer' : 'move') : 'crosshair'
    element.setPointerCapture(event.pointerId)
    return true
  }

  function point(event: PointerEvent, owner: Gesture): void {
    const rect = owner.element.getBoundingClientRect()
    if (!rect.width || !rect.height) return
    owner.point = { x: (event.clientX - rect.left) / rect.width, y: (event.clientY - rect.top) / rect.height }
  }

  function project(owner: Gesture): PdfObjectPreview | undefined {
    const dx = owner.point.x - owner.origin.x, dy = owner.point.y - owner.origin.y
    if (owner.object) {
      if (options.transformLocked() || Math.hypot(dx * owner.width, dy * owner.height) < 3) return undefined
      const { kind, bounds, angle, flipX } = owner.object
      return { kind, bounds: movedObjectBounds(bounds, dx, dy, owner.width, owner.height, owner.handle, angle), angle, flipX, moving: true }
    }
    if (owner.tool === 'select-object') return undefined
    const bounds = objectDrawBounds(owner.origin, owner.point, owner.width, owner.height, owner.tool === 'line')
    if (bounds) return { kind: owner.tool, bounds, angle: 0, flipX: owner.tool === 'line' && dx * dy < 0, moving: false }
  }

  function current(owner: Gesture): boolean {
    return options.tool() === owner.tool && options.revision() === owner.revision && options.width() === owner.width && options.height() === owner.height
  }

  function move(event: PointerEvent): boolean {
    const owner = gesture
    if (!owner || owner.pointerId !== event.pointerId) return false
    if (!current(owner)) { cancel(); return true }
    point(event, owner)
    if (owner.frame === undefined) owner.frame = requestAnimationFrame(() => {
      owner.frame = undefined
      if (gesture === owner) preview.value = project(owner)
    })
    return true
  }

  function end(event: PointerEvent): boolean {
    const owner = gesture
    if (!owner || owner.pointerId !== event.pointerId) return false
    if (!current(owner)) { cancel(); return true }
    point(event, owner)
    const final = project(owner)
    cancel()
    if (owner.object) {
      if (final) { options.transform(owner.object.id, final.bounds, owner.revision); return true }
      const cell = !owner.handle
        ? tableCellAtPoint(owner.object, owner.origin, owner.width, owner.height, options.rotation())
        : undefined
      options.select(owner.object.id, false, cell)
    } else if (final) options.create({ kind: final.kind, bounds: final.bounds, flipX: final.flipX }, owner.revision)
    return true
  }

  function lost(event: PointerEvent): void { if (gesture?.pointerId === event.pointerId) cancel() }
  onBeforeUnmount(cancel)
  return { preview, cursor, start, move, end, cancel, lost }
}
