import { PDF_SELECT_OBJECT_TOOL, PdfObjectKind } from '../../features/pdf/pdf-kinds.ts'
import { onScopeDispose, shallowRef, watch } from 'vue'
import type { PdfContentObject, PdfContentObjectInput } from '../../api/pdf-facade.ts'
import { projectPdfLinkMove, type PdfPageLink } from '../../features/pdf/pdf-link-model.ts'
import type { PdfTableCellPosition } from '../../features/pdf/pdf-table-structure.ts'
import { pdfMarqueeObjects, hitContentObject, movedObjectBounds, objectControlAt, objectDrawBounds, pdfPlacementBounds, type PdfPlacement, pdfResizeCursor, rotatedObjectAngle, tableCellAtPoint, type PdfObjectBounds, type PdfObjectControl, type PdfObjectControls, type PdfObjectTool } from './pdf-content-interaction.ts'
import type { PdfPagePoint } from './pdf-text-selection.ts'
import { bindPdfPointerLifetime, capturePdfPointer, releasePdfPointer, type PdfPointerLifetime } from './pdf-pointer-lifetime.ts'

export interface PdfObjectPreview { bounds: PdfObjectBounds; kind: PdfContentObject['kind']; angle: number; flipX: boolean; moving: boolean }

export function usePdfObjectPointer(options: {
  tool: () => PdfObjectTool | null | undefined
  transformLocked: () => boolean
  objects: () => readonly PdfContentObject[]
  selected: () => PdfContentObject | undefined
  selection?: () => readonly PdfContentObject[]
  selectGroup?: (ids: readonly string[]) => boolean
  marqueeEnabled?: () => boolean
  linkAt?: (point: PdfPagePoint) => PdfPageLink | undefined
  linkEnabled?: () => boolean
  selectLink?: (id: string) => boolean
  selectedLink?: () => string | undefined
  moveLink?: (id: string, at: PdfPagePoint, revision: number, owner: unknown) => void
  controls: () => PdfObjectControls | undefined
  owner: () => unknown
  valid?: (owner: unknown, revision: number, pageId: string) => boolean
  pageId: () => string
  revision: () => number
  rotation: () => number
  width: () => number
  height: () => number
  placement?: () => PdfPlacement | undefined
  verticalText?: () => boolean
  pageSize?: () => { width: number; height: number }
  select: (id: string, openPanel: boolean, cell?: PdfTableCellPosition) => boolean | void
  create: (input: PdfContentObjectInput, revision: number) => void
  transform: (id: string, bounds: PdfObjectBounds, revision: number, angle: number, owner: unknown) => void
}) {
  interface Gesture {
    element: HTMLElement; pointerId: number; revision: number; origin: PdfPagePoint; point: PdfPagePoint
    tool: PdfObjectTool; width: number; height: number; pageWidth: number; pageHeight: number
    rotation: number; owner: unknown; pageId: string; transformable: boolean
    dragged?: boolean; object?: PdfContentObject; handle?: PdfObjectControl; frame?: number
    link?: PdfPageLink; touch?: boolean; movingLink?: boolean
    marquee?: { contain: boolean; previous: readonly string[] }
    lifetime: PdfPointerLifetime
  }
  const marquee = shallowRef<{ box: PdfObjectBounds; ids: readonly string[] }>()
  const linkPreview = shallowRef<PdfPageLink['rectangle']>()
  const preview = shallowRef<PdfObjectPreview>()
  const cursor = shallowRef<string>()
  const activeHandle = shallowRef<PdfObjectControl>()
  const pressedImage = shallowRef<string>()
  let gesture: Gesture | undefined

  function cancel(pointerId?: number): void {
    const before = gesture
    if (pointerId !== undefined && before?.pointerId !== pointerId) return
    cursor.value = undefined
    pressedImage.value = undefined
    gesture = undefined
    activeHandle.value = undefined
    marquee.value = undefined
    linkPreview.value = undefined
    preview.value = undefined
    if (!before) return
    before.lifetime.release()
    if (before.frame !== undefined) cancelAnimationFrame(before.frame)
    releasePdfPointer(before.element, before.pointerId)
  }

  function start(event: PointerEvent, element: HTMLElement, origin: PdfPagePoint): boolean {
    const tool = options.tool()
    if (!tool || event.pointerType === 'touch' && options.placement?.()) return false
    cancel()
    event.preventDefault()
    const width = options.width(), height = options.height(), selected = options.selected()
    const pageSize = options.pageSize?.() ?? { width, height }
    if (![origin.x, origin.y, width, height, pageSize.width, pageSize.height].every(Number.isFinite)
      || width <= 0 || height <= 0 || pageSize.width <= 0 || pageSize.height <= 0) return true
    const owner = options.owner(), pageId = options.pageId(), rotation = options.rotation(), revision = options.revision(), transformable = !options.transformLocked()
    let object: PdfContentObject | undefined, handle: PdfObjectControl | undefined, link: PdfPageLink | undefined
    let box: Gesture['marquee']
    if (tool === PDF_SELECT_OBJECT_TOOL) {
      const controls = !options.transformLocked() && selected ? options.controls() : undefined
      handle = controls ? objectControlAt(controls, origin, event.pointerType) : undefined
      object = handle ? selected : hitContentObject(options.objects(), origin, width, height, options.rotation())
      if (!handle && object && (event.ctrlKey || event.metaKey || event.shiftKey) && options.selectGroup) {
        const currentIds = options.selection?.().map(item => item.id) ?? []
        const nextIds = currentIds.includes(object.id)
          ? currentIds.filter(id => id !== object.id)
          : [...currentIds, object.id]
        if (nextIds.length > 1) options.selectGroup(nextIds)
        else options.select(nextIds[0] ?? '', false)
        return true
      }
      if (!object && options.linkEnabled?.()) link = options.linkAt?.(origin)
      if (!object && !link && options.selectGroup && options.marqueeEnabled?.()) {
        box = { contain: event.altKey, previous: (event.ctrlKey || event.metaKey) ? options.selection?.().map(item => item.id) ?? [] : [] }
      }
      if (link ? !options.selectLink?.(link.id) : options.select(object?.id ?? '', false) === false) return true
      if (options.owner() !== owner || options.pageId() !== pageId || options.rotation() !== rotation || options.tool() !== tool || options.revision() !== revision
        || options.valid?.(owner, revision, pageId) === false) return true
      if (object) object = options.objects().find(candidate => candidate.id === object!.id)
      if (!object && !link && !box) return true
    }
    if (options.width() !== width || options.height() !== height || options.valid?.(owner, revision, pageId) === false) return true
    const lifetime = bindPdfPointerLifetime(element, cancel, event.pointerId)
    if (!lifetime.current()) { lifetime.release(); return true }
    gesture = { element, marquee: box, pointerId: event.pointerId, revision, origin, point: origin, tool, width, height,
      pageWidth: pageSize.width, pageHeight: pageSize.height, rotation, owner, pageId, transformable, object, handle, lifetime, link, touch: event.pointerType === 'touch' }
    activeHandle.value = handle
    if (transformable && object?.image) pressedImage.value = object.id
    cursor.value = link ? 'move' : object ? (handle ? pdfResizeCursor(handle, object.angle) : !transformable ? 'pointer' : 'move') : 'crosshair'
    if (!capturePdfPointer(element, event.pointerId)) cancel()
    return true
  }

  function point(event: PointerEvent, owner: Gesture): boolean {
    const rect = owner.element.getBoundingClientRect()
    if (![event.clientX, event.clientY, rect.left, rect.top, rect.width, rect.height].every(Number.isFinite)
      || rect.width <= 0 || rect.height <= 0) return false
    owner.point = { x: (event.clientX - rect.left) / rect.width, y: (event.clientY - rect.top) / rect.height }
    if (Math.hypot((owner.point.x - owner.origin.x) * owner.width, (owner.point.y - owner.origin.y) * owner.height) >= 4) owner.dragged = true
    return Number.isFinite(owner.point.x) && Number.isFinite(owner.point.y)
  }

  function projectMarquee(owner: Gesture) {
    if (!owner.marquee || !owner.dragged) return
    const { origin, point } = owner
    const box: PdfObjectBounds = [Math.min(origin.x, point.x), Math.min(origin.y, point.y), Math.max(origin.x, point.x), Math.max(origin.y, point.y)]
    const ids = pdfMarqueeObjects(options.objects(), box, owner.width, owner.height, owner.marquee.contain, owner.marquee.previous)
    return { box, ids }
  }

  function projectLink(owner: Gesture) {
    if (!owner.link) return
    const dx = owner.point.x - owner.origin.x, dy = owner.point.y - owner.origin.y
    if (!owner.movingLink && owner.touch && Math.hypot(dx * owner.width, dy * owner.height) < 6) return
    owner.movingLink = true
    const rect = owner.link.rectangle, next = projectPdfLinkMove(owner.link, dx, dy)
    if (Math.abs(next.x - rect.x) > 1e-12 || Math.abs(next.y - rect.y) > 1e-12) return next
  }

  function project(owner: Gesture): PdfObjectPreview | undefined {
    const dx = owner.point.x - owner.origin.x, dy = owner.point.y - owner.origin.y
    if (owner.object) {
      const { kind, bounds, angle, basisRotation } = owner.object
      const textGrip = kind === PdfObjectKind.TEXT && !!owner.handle && owner.handle !== 'rotate'
      const distance = Math.hypot(dx * owner.width, dy * owner.height)
      if (!owner.transformable || options.transformLocked() || (textGrip ? distance === 0 : distance < 3)) return undefined
      const flipX = kind === PdfObjectKind.LINE ? (owner.object.flipX !== !!owner.object.flipY) !== (Math.abs(owner.rotation - basisRotation) % 180 === 90) : owner.object.flipX
      if (owner.handle === 'rotate') return { kind, bounds, angle: rotatedObjectAngle(bounds, owner.origin, owner.point, owner.width, owner.height, angle), flipX, moving: true }
      // PDF 1.6.3 resolves each edge in local page units, even at a corner.
      const minimum = textGrip ? 1 : 20
      const next = movedObjectBounds(bounds, dx, dy, owner.width, owner.height, owner.handle, angle,
        { keepRatio: !textGrip, minimumWidth: minimum / owner.pageWidth, minimumHeight: minimum / owner.pageHeight })
      if (textGrip && next.every((value, i) => Math.abs(value - bounds[i]!) < 1e-12)) return undefined
      return { kind, bounds: next, angle, flipX, moving: true }
    }
    if (owner.tool === PDF_SELECT_OBJECT_TOOL) return undefined
    const spec = options.placement?.() ?? (owner.tool === PdfObjectKind.TEXT ? { kind: 'text' as const, vertical: options.verticalText?.() } : undefined)
    const bounds = spec && spec.kind === owner.tool
      ? pdfPlacementBounds(spec, owner.origin, owner.pageWidth, owner.pageHeight, owner.dragged ? owner.point : undefined, owner.rotation)
      : objectDrawBounds(owner.origin, owner.point, owner.width, owner.height, owner.tool === PdfObjectKind.LINE)
    if (bounds) return { kind: owner.tool, bounds, angle: 0, flipX: owner.tool === PdfObjectKind.LINE && dx * dy < 0, moving: false }
  }

  function current(owner: Gesture): boolean {
    return owner.lifetime.current() && options.valid?.(owner.owner, owner.revision, owner.pageId) !== false
      && options.owner() === owner.owner && options.pageId() === owner.pageId && options.rotation() === owner.rotation
      && options.tool() === owner.tool && options.revision() === owner.revision && options.width() === owner.width && options.height() === owner.height
      && (!options.pageSize || options.pageSize().width === owner.pageWidth && options.pageSize().height === owner.pageHeight)
      && (!owner.marquee || options.marqueeEnabled?.() === true)
      && (!owner.link || options.linkEnabled?.() === true && options.selectedLink?.() === owner.link.id)
      && (!owner.object || options.selected()?.id === owner.object.id && options.objects().some(object => object.id === owner.object!.id))
  }

  function move(event: PointerEvent): boolean {
    const owner = gesture
    if (!owner || owner.pointerId !== event.pointerId) return false
    if (!current(owner) || !point(event, owner)) { cancel(); return true }
    if (owner.frame === undefined) owner.frame = requestAnimationFrame(() => {
      owner.frame = undefined
      if (gesture === owner) {
        if (!current(owner)) { cancel(); return }
        if (owner.marquee) marquee.value = projectMarquee(owner)
        else if (owner.link) linkPreview.value = projectLink(owner)
        else preview.value = project(owner)
      }
    })
    return true
  }

  function end(event: PointerEvent): boolean {
    const owner = gesture
    if (!owner || owner.pointerId !== event.pointerId) return false
    if (!current(owner) || !point(event, owner)) { cancel(); return true }
    if (owner.marquee) {
      const final = projectMarquee(owner)
      cancel()
      if (final) options.selectGroup?.(final.ids)
      return true
    }
    if (owner.link) {
      const final = projectLink(owner)
      cancel()
      if (final) options.moveLink?.(owner.link.id, final, owner.revision, owner.owner)
      return true
    }
    const outside = owner.point.x < 0 || owner.point.x > 1 || owner.point.y < 0 || owner.point.y > 1
    const final = !owner.object && outside && (options.placement?.() || owner.tool === PdfObjectKind.TEXT) ? undefined : project(owner)
    cancel()
    if (owner.object) {
      if (final) { options.transform(owner.object.id, final.bounds, owner.revision, final.angle, owner.owner); return true }
      const cell = !owner.handle
        ? tableCellAtPoint(owner.object, owner.origin, owner.width, owner.height, options.rotation())
        : undefined
      options.select(owner.object.id, false, cell)
    } else if (final) options.create({ kind: final.kind, bounds: final.bounds, flipX: final.flipX }, owner.revision)
    return true
  }

  function lost(event: PointerEvent): void { if (gesture?.pointerId === event.pointerId) cancel() }
  watch([options.owner, options.pageId, options.revision, options.rotation, options.width, options.height, options.tool,
    () => options.verticalText?.(), () => options.pageSize?.().width, () => options.pageSize?.().height], () => cancel(), { flush: 'sync' })
  watch(() => options.selected()?.id, id => { if (gesture?.object && gesture.object.id !== id) cancel() }, { flush: 'sync' })
  watch([() => options.selectedLink?.(), () => options.linkEnabled?.()], ([id, enabled]) => {
    if (gesture?.link && (!enabled || gesture.link.id !== id)) cancel()
  }, { flush: 'sync' })
  watch(options.transformLocked, locked => { if (locked && !gesture?.link) cancel() }, { flush: 'sync' })
  onScopeDispose(cancel)
  return { activeHandle, pressedImage, preview, marquee, linkPreview, cursor, start, move, end, cancel, lost }
}
