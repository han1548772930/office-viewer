<script setup lang="ts">
import { computed, onBeforeUnmount, onMounted, ref, shallowRef, watch } from 'vue'
import { Alert, Dropdown, Spin, theme } from 'antdv-next'
import type { MenuItemType } from 'antdv-next'
import type { FPdf, PdfContentObject, PdfContentObjectInput, PdfFormField, PdfPageLink, PdfRectangle } from '../../api/pdf-facade.ts'
import type { PdfAnnotation, PdfAnnotationBounds, PdfPoint } from '../../features/pdf/pdf-annotation-model.ts'
import type { PdfPage } from '../../features/pdf/pdf-page-plan.ts'
import type { PdfTableCellPosition } from '../../features/pdf/pdf-table-structure.ts'
import type { DrawCommand, RenderSurface } from '../../rendering/contracts.ts'
import { createRenderSurface } from '../../rendering/createRenderSurface.ts'
import { interactionTint } from '../../rendering/interaction-colors.ts'
import { ribbonInvocation, visibleRibbonItems, type RibbonItem } from '../../platform/ribbon/ribbon-schema.ts'
import PdfPageLinkFocus from './PdfPageLinkFocus.vue'
import { annotationHex, hitPdfAnnotation, type PdfAnnotationStyle } from './pdf-annotation-tools.ts'
import { hitContentObject, objectHandleAt, pdfResizeCursor, movedObjectBounds, objectDraftCommands, objectFrameCommands, tableCellFrameCommands, type PdfObjectBounds, type PdfObjectTool } from './pdf-content-interaction.ts'
import type { PdfRasterQueue } from './pdf-raster-queue.ts'
import type { PdfPagePoint } from './pdf-text-selection.ts'
import type { PdfFindRectangle } from './use-pdf-find.ts'
import { usePdfObjectPointer } from './use-pdf-object-pointer.ts'
import { createPdfPageActivation } from './pdf-page-activation.ts'
import { PDF_WORKBENCH_ACTIONS } from '../../features/pdf/pdf-workbench-actions.ts'

const props = defineProps<{
  pdf: FPdf
  page: PdfPage
  revision: number
  width: number
  height: number
  queue: PdfRasterQueue
  thumbnail?: boolean
  viewportRegion?: PdfRectangle
  backgroundPage?: boolean
  activatePage?: (pageId: string) => Promise<boolean>
  includeAnnotations?: boolean
  highlights?: readonly PdfFindRectangle[]
  links?: readonly PdfPageLink[]
  pageNumber?: (pageId: string) => number | undefined
  drawingRegion?: 'link' | 'form' | 'redact'
  selectionRegion?: PdfRectangle
  redactionMarks?: readonly PdfRectangle[]
  selectedRedaction?: PdfRectangle
  editableLinks?: boolean
  updateLink?: boolean
  removeLink?: boolean
  textSelection?: readonly PdfRectangle[]
  replaceTextSelection?: boolean
  startText?: (point: PdfPagePoint, extend: boolean) => boolean
  markingText?: boolean
  annotationTool?: 'ink' | 'text'
  annotationStyle?: PdfAnnotationStyle
  annotations?: readonly PdfAnnotation[]
  selectedAnnotation?: PdfAnnotation
  editableAnnotations?: boolean
  updateAnnotation?: boolean
  removeAnnotation?: boolean
  stampMovable?: boolean
  designingFields?: boolean
  filling?: boolean
  formFields?: readonly PdfFormField[]
  activeFieldId?: string
  fieldFrames?: readonly PdfRectangle[]
  objectTool?: PdfObjectTool | null
  transformLocked?: boolean
  paintingFormat?: boolean
  objects?: readonly PdfContentObject[]
  selectedObject?: PdfContentObject
  selectedCell?: PdfTableCellPosition
  pickObject?: (id: string, openPanel: boolean, cell?: PdfTableCellPosition) => boolean
  copyObject?: boolean
  cutObject?: boolean
  pasteObject?: boolean
  contextItems?: readonly RibbonItem[]
}>()
const emit = defineEmits<{
  followLink: [linkId: string, event: MouseEvent]
  placeRegion: [region: PdfRectangle]
  editLink: [link: PdfPageLink]
  removeLink: [link: PdfPageLink]
  moveText: [point: PdfPagePoint]
  copyText: []
  textSettled: []
  drawInk: [points: readonly PdfPoint[]]
  placeNote: [point: PdfPoint]
  selectAnnotation: [id: string, openPanel?: boolean]
  moveStamp: [id: string, bounds: PdfAnnotationBounds, revision: number]
  editAnnotation: [annotation: PdfAnnotation]
  removeAnnotation: [annotation: PdfAnnotation]
  pickField: [id: string]
  releaseField: []
  selectObject: [id: string, openPanel: boolean, cell?: PdfTableCellPosition]
  editObject: [id: string, point?: PdfPagePoint]
  createObject: [input: PdfContentObjectInput, revision: number]
  transformObject: [id: string, bounds: PdfObjectBounds, revision: number]
  objectAction: [id: string, action: string]
  contextCommand: [commandId: string, params: unknown]
}>()

const { token } = theme.useToken()
const host = ref<HTMLDivElement>()
const surface = shallowRef<RenderSurface>()
const error = ref('')
const loading = ref(true)
const painted = ref(false)
const hoverLink = ref(false)
const hoverPoint = shallowRef<PdfPagePoint>()
const objectCursor = computed(() => {
  const point = hoverPoint.value
  if (!point || !painted.value || props.thumbnail) return undefined
  if (props.objectTool !== 'select-object') {
    if (props.objectTool || props.drawingRegion || props.annotationTool) return undefined
    if (props.filling) {
      const field = fieldAt(point)
      if (!field) return 'default'
      if (props.designingFields) return 'pointer'
      return field.readOnly ? 'default' : field.kind === 'text' ? 'text' : 'pointer'
    }
    return stampAt(point) ? 'move' : undefined
  }
  const selected = props.selectedObject
  if (selected && !props.paintingFormat && !props.transformLocked) {
    const handle = objectHandleAt(selected.bounds, point, props.width, props.height, selected.angle)
    if (handle) return pdfResizeCursor(handle, selected.angle)
  }
  const object = hitContentObject(props.objects ?? [], point, props.width, props.height, props.page.rotation)
  return object ? (props.paintingFormat ? 'copy' : props.transformLocked ? 'pointer' : 'move') : 'default'
})
function clearHover(): void { hoverPoint.value = undefined; hoverLink.value = false }
const pageMenu = shallowRef<{ point: PdfPagePoint; link?: PdfPageLink; copy?: boolean; annotation?: PdfAnnotation; object?: PdfContentObject }>()
const draggedRegion = shallowRef<PdfRectangle>()
const inkPreview = shallowRef<readonly PdfPoint[]>()
const stampPreview = shallowRef<PdfAnnotationBounds>()
const menuPosition = computed(() => {
  const point = pageMenu.value?.point
  return point && { left: `${point.x * 100}%`, top: `${point.y * 100}%` }
})
const contextMenu = computed(() => {
  const actions = new Map<string, RibbonItem>()
  const build = (entries: readonly RibbonItem[], prefix: string): MenuItemType[] => visibleRibbonItems(entries).map((item, index) => {
    const key = `${prefix}-${index}`
    if (item.separator) return { type: 'divider', key }
    if (item.children?.length) return { key, label: item.title, disabled: item.disabled, children: build(item.children, key) }
    actions.set(key, item)
    return { key, label: item.title, disabled: item.disabled }
  })
  return { actions, items: build(props.contextItems ?? [], 'pdf-extension') }
})
const menuItems = computed<MenuItemType[]>(() => {
  const items: MenuItemType[] = []
  if (pageMenu.value?.copy) items.push({ key: 'copy', label: '复制文字' })
  if (pageMenu.value?.copy && props.replaceTextSelection) items.push({ key: 'replace-text-selection', label: '查找或替换选中文字' })
  if (pageMenu.value?.object) items.push({ key: 'copy-object', label: '复制', disabled: !props.copyObject },
    { key: 'cut-object', label: '剪切', disabled: !props.cutObject })
  if (pageMenu.value?.object?.kind === 'text' || pageMenu.value?.object?.body) items.push({ key: 'edit-text', label: '编辑文字' })
  if (pageMenu.value?.object?.chart) items.push({ key: 'edit-chart', label: '编辑图表数据' })
  if (props.pasteObject) items.push({ key: 'paste-object', label: '粘贴' })
  if (pageMenu.value?.link) items.push({ key: 'edit', label: '编辑链接', disabled: !props.updateLink },
    { key: 'remove', label: '删除链接', danger: true, disabled: !props.removeLink })
  if (pageMenu.value?.annotation) items.push({ key: 'edit-annotation', label: '编辑批注', disabled: !props.updateAnnotation },
    { key: 'remove-annotation', label: '删除批注', danger: true, disabled: !props.removeAnnotation })
  if (pageMenu.value?.object) items.push({ key: 'properties', label: '对象属性' }, { key: 'front', label: '置于顶层' }, { key: 'back', label: '置于底层' },
    { key: 'forward', label: '上移一层' }, { key: 'backward', label: '下移一层' }, { key: 'remove-object', label: '删除对象', danger: true })
  if (pageMenu.value?.object?.kind === 'image') items.push({ key: 'replace-image', label: '替换图片' })
  if (contextMenu.value.items.length) {
    if (items.length) items.push({ type: 'divider' })
    items.push(...contextMenu.value.items)
  }
  return items
})
let active = true
let source: HTMLCanvasElement | undefined
let sourceVersion = 0
let renderedDpi: number | undefined
let pressPoint: { x: number; y: number } | undefined
type StampDrag = { kind: 'stamp'; stamp: PdfAnnotation; revision: number }
let drag: {
  element: HTMLElement; pointerId: number; origin: PdfPagePoint; clientX: number; clientY: number; point: PdfPagePoint; frame?: number
} & ({ kind: 'region' | 'note' } | { kind: 'text'; moved: boolean } | { kind: 'ink'; points: PdfPoint[] } | StampDrag) | undefined
const objectPointer = usePdfObjectPointer({
  transformLocked: () => !!props.transformLocked, tool: () => props.objectTool, objects: () => props.objects ?? [], selected: () => props.selectedObject,
  revision: () => props.revision, rotation: () => props.page.rotation, width: () => props.width, height: () => props.height,
  select: (id, openPanel, cell) => props.pickObject ? props.pickObject(id, openPanel, cell) : emit('selectObject', id, openPanel, cell),
  create: (input, revision) => emit('createObject', input, revision),
  transform: (id, bounds, revision) => emit('transformObject', id, bounds, revision),
})
const pageActivation = createPdfPageActivation()
let releasePageActivation: (() => void) | undefined

function activatePointer(event: PointerEvent): void {
  if (!event.isPrimary || event.button !== 0 || !(event.currentTarget instanceof HTMLElement)) return
  const element = event.currentTarget
  if (!props.backgroundPage) { onPointerDown(event, element); return }
  if (!props.activatePage || !painted.value) return
  const activate = props.activatePage, pageId = props.page.id
  releasePageActivation?.()
  const release = () => {
    element.ownerDocument.removeEventListener('pointerup', finish, true)
    element.ownerDocument.removeEventListener('pointercancel', finish, true)
    if (releasePageActivation === release) releasePageActivation = undefined
  }
  const finish = (end: PointerEvent) => { if (end.pointerId === event.pointerId) { pageActivation.end(end.pointerId); release() } }
  releasePageActivation = release
  element.ownerDocument.addEventListener('pointerup', finish, true)
  element.ownerDocument.addEventListener('pointercancel', finish, true)
  void pageActivation.begin(event.pointerId, () => activate(pageId), () => {
    if (element.isConnected && props.page.id === pageId && !props.backgroundPage) onPointerDown(event, element)
  }).catch(() => { /* Input owner rejected the page change. */ }).finally(release)
}

function pointAt(event: MouseEvent, element: HTMLElement): PdfPagePoint | undefined {
  const bounds = element.getBoundingClientRect()
  if (!bounds.width || !bounds.height) return
  return { x: (event.clientX - bounds.left) / bounds.width, y: (event.clientY - bounds.top) / bounds.height }
}

function contains({ x, y, width, height }: PdfRectangle, point: PdfPagePoint): boolean {
  return point.x >= x && point.x < x + width && point.y >= y && point.y < y + height
}

function linkAt(event: MouseEvent): PdfPageLink | undefined {
  if (!painted.value || !props.links?.length || !(event.currentTarget instanceof HTMLElement)) return
  const point = pointAt(event, event.currentTarget)
  if (!point) return
  for (let index = props.links.length - 1; index >= 0; index--) {
    const link = props.links[index]!
    if (contains(link.rectangle, point)) return link
  }
}

function fieldAt(point: PdfPagePoint): PdfFormField | undefined {
  const fields = props.formFields ?? []
  for (let index = fields.length - 1; index >= 0; index--) {
    const field = fields[index]!, [x, y, right, bottom] = field.bounds
    if (point.x >= x && point.x <= right && point.y >= y && point.y <= bottom) return field
  }
}

function stampAt(point: PdfPagePoint): PdfAnnotation | undefined {
  if (!props.stampMovable || !props.annotations?.length) return
  const annotation = hitPdfAnnotation(props.annotations, [point.x, point.y], props.page, props.width, props.height)
  if (annotation?.kind === 'stamp') return annotation
}

function onPointerDown(event: PointerEvent, element: HTMLElement): void {
  if (!event.isPrimary || event.button !== 0 || !painted.value) return
  const point = pointAt(event, element)
  if (!point) return
  cancelPointer()
  pageMenu.value = undefined
  if (props.paintingFormat && props.objectTool === 'select-object') {
    const target = hitContentObject(props.objects ?? [], point, props.width, props.height, props.page.rotation)
    event.preventDefault()
    if (target) emit('selectObject', target.id, false)
    return
  }
  if (props.objectTool && objectPointer.start(event, element, point)) return
  if (props.filling) {
    event.preventDefault()
    const field = fieldAt(point)
    if (field) { emit('pickField', field.id); return }
    emit('releaseField')
    return
  }
  const pointer = { element, pointerId: event.pointerId, origin: point, point, clientX: event.clientX, clientY: event.clientY }
  const stamp = stampAt(point)
  if (stamp) {
    event.preventDefault()
    drag = { ...pointer, kind: 'stamp', stamp, revision: props.revision }
    element.setPointerCapture(event.pointerId)
    emit('selectAnnotation', stamp.id, false)
    return
  }
  if (!props.drawingRegion && !props.annotationTool && !props.markingText) pressPoint = { x: event.clientX, y: event.clientY }
  if (!props.drawingRegion && !props.annotationTool && !props.startText?.(point, event.shiftKey)) return
  event.preventDefault()
  if (props.drawingRegion) drag = { ...pointer, kind: 'region' }
  else if (props.annotationTool === 'ink') {
    const points = [[clamp(point.x), clamp(point.y)]] as PdfPoint[]
    inkPreview.value = points
    drag = { ...pointer, kind: 'ink', points }
  } else if (props.annotationTool === 'text') drag = { ...pointer, kind: 'note' }
  else drag = { ...pointer, kind: 'text', moved: false }
  element.setPointerCapture(event.pointerId)
}

function clamp(value: number): number { return Math.max(0, Math.min(1, value)) }

function dragRectangle({ origin, point }: NonNullable<typeof drag>): PdfRectangle {
  return { x: Math.min(origin.x, point.x), y: Math.min(origin.y, point.y), width: Math.abs(point.x - origin.x), height: Math.abs(point.y - origin.y) }
}

function dragStamp(current: NonNullable<typeof drag> & StampDrag): PdfAnnotationBounds {
  const { point, origin, stamp } = current
  return movedObjectBounds(stamp.bounds, point.x - origin.x, point.y - origin.y, props.width, props.height)
}

function updateDrag(current: NonNullable<typeof drag>, event: PointerEvent): void {
  const point = pointAt(event, current.element)
  if (point) current.point = { x: clamp(point.x), y: clamp(point.y) }
  if (current.kind === 'text' && Math.hypot(event.clientX - current.clientX, event.clientY - current.clientY) > 4) {
    current.moved = true
    pressPoint = undefined
  }
  if (current.kind === 'ink' && current.points.length < 8192) {
    const last = current.points[current.points.length - 1]!
    if (Math.hypot((current.point.x - last[0]) * props.width, (current.point.y - last[1]) * props.height) >= 1.5) current.points.push([current.point.x, current.point.y])
  }
}

function updateHover(event: PointerEvent): void {
  if (event.pointerType === 'touch' || !event.isPrimary || !(event.currentTarget instanceof HTMLElement)) { clearHover(); return }
  const point = pointAt(event, event.currentTarget)
  if (!point || point.x < 0 || point.x > 1 || point.y < 0 || point.y > 1) { clearHover(); return }
  hoverPoint.value = point
  hoverLink.value = !props.drawingRegion && !props.annotationTool && !props.markingText && !props.filling && !props.objectTool && !!linkAt(event)
}

function onPointerMove(event: PointerEvent): void {
  if (objectPointer.move(event)) return
  const current = drag
  if (!current) { if (event.isPrimary) updateHover(event); return }
  if (event.pointerId !== current.pointerId) return
  updateDrag(current, event)
  if (current.frame !== undefined) return
  current.frame = requestAnimationFrame(() => {
    current.frame = undefined
    if (drag !== current) return
    if (current.kind === 'region') draggedRegion.value = dragRectangle(current)
    else if (current.kind === 'stamp') stampPreview.value = dragStamp(current)
    else if (current.kind === 'text' && current.moved) emit('moveText', current.point)
    else if (current.kind === 'ink') inkPreview.value = current.points.slice()
  })
}

function onPointerUp(event: PointerEvent): void {
  if (objectPointer.end(event)) { updateHover(event); return }
  const current = drag
  if (!current || event.pointerId !== current.pointerId) return
  updateDrag(current, event)
  const clickPoint = pressPoint
  cancelPointer()
  if (current.kind === 'region') {
    const region = dragRectangle(current)
    if (props.drawingRegion && region.width * props.width >= 3 && region.height * props.height >= 3) emit('placeRegion', region)
  } else if (current.kind === 'stamp') {
    if (props.stampMovable && current.revision === props.revision && Math.hypot(event.clientX - current.clientX, event.clientY - current.clientY) >= 3) {
      emit('moveStamp', current.stamp.id, dragStamp(current), current.revision)
    }
  } else if (current.kind === 'text') {
    if (current.moved) emit('moveText', current.point)
    else pressPoint = clickPoint
    emit('textSettled')
  } else if (current.kind === 'ink') {
    const point: PdfPoint = [current.point.x, current.point.y]
    if (current.points.length < 8192) current.points.push(point)
    if (current.points.some(other => other[0] !== point[0] || other[1] !== point[1])) emit('drawInk', current.points)
  } else if (current.kind === 'note') emit('placeNote', [current.point.x, current.point.y])
}

function cancelPointer(pointerId?: number): void {
  if (pointerId !== undefined && drag && drag.pointerId !== pointerId) return
  pressPoint = undefined
  draggedRegion.value = undefined
  inkPreview.value = undefined
  stampPreview.value = undefined
  objectPointer.cancel(pointerId)
  const current = drag
  drag = undefined
  if (!current) return
  if (current.frame !== undefined) cancelAnimationFrame(current.frame)
  if (current.element.hasPointerCapture(current.pointerId)) current.element.releasePointerCapture(current.pointerId)
}

function lostPointerCapture(event: PointerEvent): void { objectPointer.lost(event); if (drag?.pointerId === event.pointerId) cancelPointer(event.pointerId) }

function onPageClick(event: MouseEvent): void {
  const point = pressPoint
  pressPoint = undefined
  if (!point || props.drawingRegion || props.annotationTool || props.markingText || props.filling || props.objectTool || !event.isTrusted || event.defaultPrevented || event.button !== 0
    || Math.hypot(event.clientX - point.x, event.clientY - point.y) > 5) return
  const link = linkAt(event)
  if (link) { emit('followLink', link.id, event); return }
  if (props.annotations?.length && event.currentTarget instanceof HTMLElement) {
    const at = pointAt(event, event.currentTarget)
    const annotation = at && hitPdfAnnotation(props.annotations, [at.x, at.y], props.page, props.width, props.height)
    if (annotation) emit('selectAnnotation', annotation.id)
  }
}

async function openPageMenu(event: MouseEvent): Promise<void> {
  if (!(event.currentTarget instanceof HTMLElement)) return
  const element = event.currentTarget, pageId = props.page.id
  if (props.backgroundPage) {
    event.preventDefault()
    event.stopPropagation()
    if (!props.activatePage || !await props.activatePage(pageId) || !element.isConnected || props.page.id !== pageId) return
  }
  if (props.drawingRegion || props.selectionRegion || props.annotationTool || props.filling) return
  const point = pointAt(event, element)
  if (point && props.objectTool === 'select-object') {
    const object = hitContentObject(props.objects ?? [], point, props.width, props.height, props.page.rotation)
    if (object || props.pasteObject || contextMenu.value.items.length) { event.preventDefault(); event.stopPropagation(); pageMenu.value = { point, object } }
    return
  }
  if (props.objectTool) return
  const link = props.editableLinks && point ? props.links?.findLast(link => contains(link.rectangle, point)) : undefined
  const copy = point && props.textSelection?.some(rectangle => contains(rectangle, point))
  const annotation = point && props.editableAnnotations && props.annotations && hitPdfAnnotation(props.annotations, [point.x, point.y], props.page, props.width, props.height)
  if (!point || (!link && !copy && !annotation && !props.pasteObject && !contextMenu.value.items.length)) return
  event.preventDefault()
  event.stopPropagation()
  pageMenu.value = { point, link, copy, annotation: annotation || undefined }
}

function editTextObject(event: MouseEvent): void {
  if (!event.isTrusted || props.objectTool !== 'select-object' || !(event.currentTarget instanceof HTMLElement)) return
  const point = pointAt(event, event.currentTarget)
  const object = point && hitContentObject(props.objects ?? [], point, props.width, props.height, props.page.rotation)
  if (object?.kind === 'text' || object?.chart || object?.body) { event.preventDefault(); emit('editObject', object.id, point) }
}

async function openLinkMenu(link: PdfPageLink, event: KeyboardEvent): Promise<void> {
  if (!props.editableLinks || props.drawingRegion || props.selectionRegion) return
  event.preventDefault()
  event.stopPropagation()
  if (props.backgroundPage && (!props.activatePage || !await props.activatePage(props.page.id))) return
  const { x, y, width, height } = link.rectangle
  pageMenu.value = { point: { x: x + width / 2, y: y + height / 2 }, link }
}

function runPageMenu(action: string | number): void {
  const menu = pageMenu.value
  pageMenu.value = undefined
  const extension = contextMenu.value.actions.get(String(action))
  if (extension) {
    const invocation = ribbonInvocation(extension)
    if (menu && invocation) emit('contextCommand', invocation.commandId, invocation.params)
    return
  }
  if (action === 'paste-object' && menu && props.pasteObject) {
    emit('contextCommand', PDF_WORKBENCH_ACTIONS.paste, { pageId: props.page.id, at: [menu.point.x, menu.point.y] })
    return
  }
  if (menu?.object && props.objectTool === 'select-object') { emit('objectAction', menu.object.id, String(action)); return }
  if (action === 'copy' && menu?.copy) { emit('copyText'); return }
  if (action === 'replace-text-selection' && menu?.copy && props.replaceTextSelection) {
    emit('contextCommand', PDF_WORKBENCH_ACTIONS.replaceSelection, { pageId: props.page.id })
    return
  }
  if (menu?.annotation && props.editableAnnotations) {
    if (action === 'edit-annotation' && props.updateAnnotation) { emit('editAnnotation', menu.annotation); return }
    if (action === 'remove-annotation' && props.removeAnnotation) { emit('removeAnnotation', menu.annotation); return }
  }
  const link = menu?.link
  if (!link || !props.editableLinks) return
  if (action === 'edit' && props.updateLink) emit('editLink', link)
  if (action === 'remove' && props.removeLink) emit('removeLink', link)
}

watch([() => props.pdf, () => props.page, () => props.revision, () => props.drawingRegion, () => props.editableLinks,
  () => props.annotationTool, () => props.markingText, () => props.editableAnnotations, () => props.stampMovable, () => props.filling, () => props.objectTool,
  () => props.contextItems], () => {
  hoverLink.value = false
  pageMenu.value = undefined
  cancelPointer()
})
watch(() => props.transformLocked, locked => { if (locked) objectPointer.cancel() })
watch(() => props.selectedAnnotation?.id, id => { if (drag?.kind === 'stamp' && drag.stamp.id !== id) cancelPointer() })
watch(() => props.startText, start => {
  if (!start && drag?.kind === 'text') cancelPointer()
})
watch(() => props.textSelection?.length, count => {
  const menu = pageMenu.value
  if (!count && menu?.copy) {
    pageMenu.value = menu.link || menu.annotation || menu.object ? { ...menu, copy: false } : undefined
  }
})
watch([() => props.width, () => props.height], objectPointer.cancel)

// The wrapper keeps zoom and layout in CSS pixels. Limit the backing store and
// PDF raster independently so a large page at high zoom cannot allocate both at full size.
const geometry = computed(() => {
  const targetDpr = props.thumbnail ? 1 : Math.min(2, globalThis.devicePixelRatio || 1)
  const maxPixels = props.thumbnail ? 24_000 : 3_000_000
  const maxSide = props.thumbnail ? 180 : 3072
  const scale = Math.min(targetDpr, maxSide / Math.max(props.width, props.height), Math.sqrt(maxPixels / props.width / props.height))
  const width = Math.max(1, Math.floor(props.width * scale))
  const height = Math.max(1, Math.floor(props.height * scale))
  const pageSide = props.page.rotation % 180 === 0 ? props.page.width : props.page.height
  const dpi = Math.max(1, Math.min(216, Math.floor(width * 72 / pageSide)))
  return { width, height, dpi }
})
const canvasStyle = computed(() => ({
  width: `${geometry.value.width}px`,
  height: `${geometry.value.height}px`,
  transform: `scale(${props.width / geometry.value.width}, ${props.height / geometry.value.height})`,
}))

function resetRaster(current: RenderSurface): void {
  current.resize(1, 1, 1)
  current.render({ width: 1, height: 1, background: '#fff', commands: [] })
  if (source) source.width = source.height = 1
}

watch([surface, () => props.pdf, () => props.page, () => props.revision, () => geometry.value.dpi, () => props.includeAnnotations],
  ([current, pdf, page, revision, , includeAnnotations], previous, cleanup) => {
    if (!current || !host.value) return
    const dpi = geometry.value.dpi
    const pageChanged = !previous || previous[0] !== current || previous[1] !== pdf || previous[2] !== page || previous[5] !== includeAnnotations
    if (pageChanged) {
      painted.value = false
      clearHover()
      pressPoint = undefined
      renderedDpi = undefined
      resetRaster(current)
    }
    // Page changes keep the immutable geometry identity of unaffected pages.
    // A revision still cancels an unfinished request through watcher cleanup.
    if (painted.value && renderedDpi === dpi) {
      loading.value = false
      return
    }
    const controller = new AbortController()
    cleanup(() => controller.abort())
    const { signal } = controller
    const ownerDocument = host.value.ownerDocument
    const ownsFrame = () => active && !signal.aborted && surface.value === current && props.pdf === pdf
      && props.page === page && props.revision === revision && pdf.can('view')
    loading.value = true
    error.value = ''
    void props.queue.run(() => pdf.renderPage(page.id, { dpi, signal, includeAnnotations }), signal, !!(props.thumbnail || props.backgroundPage)).then(raster => {
      if (!ownsFrame()) return
      const { width, height, pixels } = raster
      if (width <= 0 || height <= 0 || pixels.byteLength !== width * height * 4) {
        throw new Error('PDF 页面像素尺寸无效。')
      }
      source ??= ownerDocument.createElement('canvas')
      source.width = width
      source.height = height
      const context = source.getContext('2d')
      if (!context) throw new Error('无法写入 PDF 页面画布。')
      const rgba = new Uint8ClampedArray(pixels.buffer, pixels.byteOffset, pixels.byteLength)
      context.putImageData(new ImageData(rgba, width, height), 0, 0)
      painted.value = true
      renderedDpi = dpi
      sourceVersion++
      paint(current)
    }).catch(reason => {
      if (!ownsFrame()) return
      error.value = reason instanceof Error ? reason.message : '无法显示 PDF 页面。'
    }).finally(() => {
      if (ownsFrame()) loading.value = false
    })
  }, { flush: 'post' })

function paint(current: RenderSurface): void {
  if (!painted.value || !source) return
  const { width, height } = geometry.value
  current.resize(width, height, 1)
  const commands: DrawCommand[] = [{
    kind: 'image', source, sourceVersion, x: 0, y: 0, width, height,
  }]
  if (props.thumbnail && props.viewportRegion) {
    const { x, y, width: w, height: h } = props.viewportRegion
    // The inset keeps the outline visible even when the entire page is in view.
    const stroke = Math.min(1.5, w * width, h * height)
    commands.push({ kind: 'rect', x: x * width + stroke / 2, y: y * height + stroke / 2,
      width: Math.max(0, w * width - stroke), height: Math.max(0, h * height - stroke),
      fill: interactionTint(token.value.colorPrimary, .08), stroke: token.value.colorPrimary, strokeWidth: stroke })
  }
  const fill = interactionTint(token.value.colorWarning, 0.38)
  for (const rectangle of props.highlights ?? []) {
    commands.push({ kind: 'rect', x: rectangle.x * width, y: rectangle.y * height,
      width: rectangle.width * width, height: rectangle.height * height, fill, clip: { x: 0, y: 0, width, height } })
  }
  const selectionFill = interactionTint(token.value.colorPrimary, 0.29)
  for (const rectangle of props.textSelection ?? []) {
    commands.push({ kind: 'rect', x: rectangle.x * width, y: rectangle.y * height,
      width: rectangle.width * width, height: rectangle.height * height, fill: selectionFill, clip: { x: 0, y: 0, width, height } })
  }
  const region = draggedRegion.value ?? props.selectionRegion
  const regionColor = props.drawingRegion === 'redact' ? token.value.colorError : token.value.colorPrimary
  if (region) commands.push({ kind: 'rect', x: region.x * width, y: region.y * height, width: region.width * width,
    height: region.height * height, fill: interactionTint(regionColor, 0.17), stroke: regionColor,
    strokeWidth: 2, clip: { x: 0, y: 0, width, height } })
  for (const mark of props.redactionMarks ?? []) {
    commands.push({ kind: 'rect', x: mark.x * width, y: mark.y * height, width: mark.width * width, height: mark.height * height,
      fill: interactionTint(token.value.colorError, mark === props.selectedRedaction ? .20 : .08), stroke: token.value.colorError,
      strokeWidth: mark === props.selectedRedaction ? 3 : 2, clip: { x: 0, y: 0, width, height } })
  }
  const selected = stampPreview.value ?? props.selectedAnnotation?.bounds
  if (selected) {
    const [left, top, right, bottom] = selected
    commands.push({ kind: 'rect', x: left * width, y: top * height, width: (right - left) * width, height: (bottom - top) * height,
      fill: 'transparent', stroke: token.value.colorPrimary, strokeWidth: 2, clip: { x: 0, y: 0, width, height } })
  }
  const ink = inkPreview.value, style = props.annotationStyle
  if (ink && style) {
    const horizontal = props.page.rotation % 180 === 0
    const lineWidth = Math.max(.5, style.lineWidth * width / (horizontal ? props.page.width : props.page.height))
    const color = interactionTint(annotationHex(style.color), style.opacity)
    for (let index = 1; index < ink.length; index++) {
      const [x1, y1] = ink[index - 1]!, [x2, y2] = ink[index]!
      commands.push({ kind: 'line', x1: x1 * width, y1: y1 * height, x2: x2 * width, y2: y2 * height, color, width: lineWidth,
        clip: { x: 0, y: 0, width, height } })
    }
  }
  if (props.filling) {
    for (const field of props.formFields ?? []) {
      const [left, top, right, bottom] = field.bounds, focused = field.id === props.activeFieldId
      const color = field.readOnly ? token.value.colorTextDisabled : token.value.colorPrimary
      commands.push({ kind: 'rect', x: left * width, y: top * height, width: (right - left) * width, height: (bottom - top) * height,
        fill: interactionTint(color, field.readOnly ? .04 : .1), stroke: color, strokeWidth: focused ? 2 : 1, clip: { x: 0, y: 0, width, height } })
    }
  }
  for (const { x, y, width: w, height: h } of props.fieldFrames ?? []) {
    commands.push({ kind: 'rect', x: x * width, y: y * height, width: w * width, height: h * height,
      fill: interactionTint(token.value.colorPrimary, .10), stroke: token.value.colorPrimary, strokeWidth: 1 })
  }
  const objectPreview = objectPointer.preview.value
  if (objectPreview && !objectPreview.moving) {
    commands.push(...objectDraftCommands(objectPreview.bounds, objectPreview.kind, objectPreview.flipX, width, height,
      token.value.colorPrimary, interactionTint(token.value.colorPrimary, .14)))
  } else if (props.selectedObject && props.objectTool === 'select-object') {
    const bounds = objectPreview?.bounds ?? props.selectedObject.bounds
    if (props.selectedCell) commands.push(...tableCellFrameCommands(props.selectedObject, bounds, props.selectedCell, width, height, props.page.rotation,
      token.value.colorPrimary, interactionTint(token.value.colorPrimary, .12)))
    commands.push(...objectFrameCommands(bounds, props.selectedObject.angle, width, height, token.value.colorPrimary,
      token.value.colorBgContainer, width / props.width, !props.transformLocked))
  }
  current.render({ width, height, background: '#fff', commands })
}

watch([() => geometry.value.width, () => geometry.value.height, () => props.highlights, () => props.viewportRegion, () => token.value.colorWarning, () => token.value.colorBgContainer,
  draggedRegion, () => props.selectionRegion, () => props.textSelection, () => token.value.colorPrimary, () => token.value.colorError, inkPreview,
  () => props.redactionMarks, () => props.selectedRedaction, stampPreview,
  () => props.annotationStyle, () => props.selectedAnnotation, () => props.filling, () => props.formFields, () => props.activeFieldId, () => props.fieldFrames,
  objectPointer.preview, () => props.transformLocked, () => props.selectedObject, () => props.selectedCell, () => props.objectTool], () => {
  if (surface.value) paint(surface.value)
}, { flush: 'post' })

onMounted(async () => {
  if (!host.value) return
  try {
    const created = await createRenderSurface(host.value, { preferredBackend: props.thumbnail ? 'canvas2d' : 'webgpu' })
    if (!active) created.dispose()
    else surface.value = created
  } catch (reason) {
    if (!active) return
    loading.value = false
    error.value = reason instanceof Error ? reason.message : '无法创建 PDF 页面画布。'
  }
})

onBeforeUnmount(() => {
  active = false
  pageActivation.cancel()
  releasePageActivation?.()
  cancelPointer()
  surface.value?.dispose()
  if (source) source.width = source.height = 1
  source = undefined
})
</script>

<template>
  <div class="pdf-page-canvas" :class="{ 'has-link': hoverLink, 'is-drawing-link': drawingRegion === 'link', 'is-drawing-form': drawingRegion === 'form', 'is-drawing-redaction': drawingRegion === 'redact', 'is-selecting-text': !!startText, 'is-annotating': !!annotationTool,
    'is-object-tool': !!objectTool, 'is-object-drawing': objectTool && objectTool !== 'select-object' }" :aria-busy="loading"
    :data-pdf-find-highlights="highlights?.length || undefined" :data-pdf-text-selection="textSelection?.length || undefined" :data-pdf-annotation-tool="annotationTool"
    :data-pdf-object-tool="objectTool ?? undefined" :data-pdf-selected-object="selectedObject?.id"
    :data-pdf-viewport-region="viewportRegion ? JSON.stringify(viewportRegion) : undefined"
    :data-pdf-redaction-marks="redactionMarks?.length || undefined"
    :style="{ width: `${width}px`, height: `${height}px`, cursor: objectPointer.cursor.value ?? objectCursor }"
    @pointerdown="activatePointer" @pointermove="onPointerMove" @pointerup="onPointerUp" @pointerleave="clearHover"
    @pointercancel="cancelPointer($event.pointerId)" @lostpointercapture="lostPointerCapture"
    @click="onPageClick" @dblclick="editTextObject" @contextmenu="openPageMenu">
    <div ref="host" class="pdf-raster" :style="canvasStyle" />
    <div v-if="loading && !painted && !thumbnail" class="pdf-raster-state" role="status" aria-label="正在绘制 PDF 页面"><Spin /></div>
    <Alert v-if="error && !thumbnail" class="pdf-raster-error" type="error" :title="error" show-icon />
    <PdfPageLinkFocus v-if="painted && links?.length && !drawingRegion && !selectionRegion && !annotationTool && !markingText && !filling && !objectTool" :links="links" :page-number="pageNumber" :editable="editableLinks"
      @follow="(id, event) => emit('followLink', id, event)" @menu="openLinkMenu" />
    <Dropdown v-if="editableLinks || textSelection?.length || editableAnnotations || objectTool === 'select-object' || pasteObject || contextMenu.items.length" :open="!!pageMenu" :trigger="['click']" placement="bottomLeft" auto-focus destroy-on-hidden
      :menu="{ items: menuItems, onClick: ({ key }) => runPageMenu(key) }" @open-change="open => { if (!open) pageMenu = undefined }">
      <span class="pdf-page-menu-anchor" :style="menuPosition" tabindex="-1" />
    </Dropdown>
    <slot />
  </div>
</template>

<style scoped>
.pdf-page-canvas { position: relative; flex: none; overflow: hidden; background: white; }
.pdf-page-canvas.is-selecting-text { cursor: text; touch-action: none; user-select: none; }
.pdf-page-canvas.has-link { cursor: pointer; }
.pdf-page-canvas.is-drawing-link, .pdf-page-canvas.is-drawing-form, .pdf-page-canvas.is-drawing-redaction, .pdf-page-canvas.is-annotating, .pdf-page-canvas.is-object-drawing { cursor: crosshair; touch-action: none; user-select: none; }
.pdf-page-canvas.is-object-tool { touch-action: none; user-select: none; }
.pdf-page-menu-anchor { position: absolute; width: 1px; height: 1px; pointer-events: none; }
.pdf-raster { position: absolute; inset: 0 auto auto 0; transform-origin: top left; }
.pdf-raster-state { position: absolute; inset: 0; display: grid; place-items: center; pointer-events: none; }
.pdf-raster-error { position: absolute; inset: 12px 12px auto; color: v-bind('token.colorErrorText'); }
</style>
