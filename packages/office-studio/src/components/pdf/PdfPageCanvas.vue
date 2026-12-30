<script setup lang="ts">
import { PDF_SELECT_OBJECT_TOOL, PdfAnnotationType, PdfFieldKind, PdfObjectKind } from '../../features/pdf/pdf-kinds.ts'
import { computed, onBeforeUnmount, onMounted, ref, shallowRef, watch } from 'vue'
import { Alert, Dropdown, Spin, theme } from 'antdv-next'
import type { MenuItemType } from 'antdv-next'
import type { FPdf, PdfContentObject, PdfContentObjectInput, PdfFormField, PdfPageLink, PdfRectangle } from '../../api/pdf-facade.ts'
import { pdfLinkAt, type PdfLinkTarget } from '../../features/pdf/pdf-link-model.ts'
import { pdfAnnotationAboveContent } from '../../features/pdf/pdf-element-stack.ts'
import { pdfAnnotationOutline } from '../../features/pdf/pdf-annotation-transform.ts'
import type { PdfAnnotation, PdfAnnotationBounds, PdfPoint } from '../../features/pdf/pdf-annotation-model.ts'
import type { PdfPage } from '../../features/pdf/pdf-page-plan.ts'
import type { PdfTableCellPosition } from '../../features/pdf/pdf-table-structure.ts'
import type { DrawCommand, RenderSurface } from '../../rendering/contracts.ts'
import { createRenderSurface } from '../../rendering/createRenderSurface.ts'
import { interactionTint } from '../../rendering/interaction-colors.ts'
import './pdf-context-menu.css'
import { pdfContextInvocation, pdfContextGroups, pdfQuickTiles } from './pdf-context-menu.ts'
import { ribbonInvocation, type RibbonGroup, type RibbonItem } from '../../platform/ribbon/ribbon-schema.ts'
import PdfTransformControls from './PdfTransformControls.vue'
import PdfPageLinkFocus from './PdfPageLinkFocus.vue'
import { appendPdfInkPreview, appendPdfMarkerPreview, createPdfPreviewLayer, type PdfPreviewPath } from './pdf-annotation-preview.ts'
import { hitPdfAnnotation, type PdfMarkerKind, type PdfAnnotationStyle } from './pdf-annotation-tools.ts'
import { objectFrameCommands, hitContentObject, objectControlAt, objectControlLayout, pdfResizeCursor, pdfPlacementBounds, pdfPlacementPreview, type PdfPlacement, objectDraftCommands, tableCellAtPoint, tableCellFrameCommands, type PdfObjectBounds, type PdfObjectTool } from './pdf-content-interaction.ts'
import type { PdfRasterQueue } from './pdf-raster-queue.ts'
import type { PdfPagePoint } from './pdf-text-selection.ts'
import type { PdfFindRectangle } from './use-pdf-find.ts'
import { usePdfObjectPointer } from './use-pdf-object-pointer.ts'
import { usePdfPagePointer } from './use-pdf-page-pointer.ts'
import { usePdfAnnotationPreview, usePdfLinkPreview, usePdfObjectPreview } from './use-pdf-object-preview.ts'
import { usePdfPageRaster } from './use-pdf-page-raster.ts'
import { createPdfPageActivation } from './pdf-page-activation.ts'
import { bindPdfPointerLifetime, pdfPointerElement } from './pdf-pointer-lifetime.ts'
import { PDF_WORKBENCH_ACTIONS } from '../../features/pdf/pdf-workbench-actions.ts'

const props = defineProps<{
  pdf: FPdf
  page: PdfPage
  revision: number
  width: number
  height: number
  queue: PdfRasterQueue
  thumbnail?: boolean
  preload?: boolean
  viewportRegion?: PdfRectangle
  zoomPreview?: boolean
  palettePoint?: PdfPagePoint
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
  followDisabled?: (target: PdfLinkTarget) => boolean
  editableLinks?: boolean
  updateLink?: boolean
  linkMovable?: boolean
  selectedLinkId?: string
  pickLink?: (id: string) => boolean
  removeLink?: boolean
  textSelection?: readonly PdfRectangle[]
  replaceTextSelection?: boolean
  startText?: (point: PdfPagePoint, extend: boolean) => boolean
  markingText?: boolean
  markerKind?: PdfMarkerKind
  annotationTool?: 'ink' | 'text'
  annotationStyle?: PdfAnnotationStyle
  annotations?: readonly PdfAnnotation[]
  selectedAnnotation?: PdfAnnotation
  pickAnnotation?: (id: string, openPanel: boolean) => boolean
  editableAnnotations?: boolean
  updateAnnotation?: boolean
  removeAnnotation?: boolean
  stampMovable?: boolean
  annotationTransformable?: boolean
  designingFields?: boolean
  filling?: boolean
  hand?: boolean
  formFields?: readonly PdfFormField[]
  activeFieldId?: string
  fieldFrames?: readonly PdfRectangle[]
  placementSpec?: PdfPlacement
  verticalText?: boolean
  objectTool?: PdfObjectTool | null
  transformLocked?: boolean
  paintingFormat?: boolean
  objects?: readonly PdfContentObject[]
  editingTextBoxId?: string
  editingContentObjectId?: string
  editingContentObjectBody?: PdfContentObject['body']
  editingContentObjectBounds?: PdfContentObject['bounds']
  selectedObject?: PdfContentObject
  objectSelection?: readonly PdfContentObject[]
  pickObjectGroup?: (ids: readonly string[]) => boolean
  interactionOwner?: unknown
  interactionCurrent?: (owner: unknown, revision: number, pageId: string) => boolean
  selectedCell?: PdfTableCellPosition
  pickObject?: (id: string, openPanel: boolean, cell?: PdfTableCellPosition) => boolean
  applyObjectTransform?: (id: string, bounds: PdfObjectBounds, revision: number, angle: number, owner: unknown) => boolean
  objectContextItems?: (object: PdfContentObject) => RibbonItem[]
  addTextMenu?: RibbonItem
  pasteMenu?: RibbonItem
  pasteObject?: boolean
  contextItems?: readonly RibbonGroup[]
}>()
const emit = defineEmits<{
  followLink: [linkId: string, event: MouseEvent]
  placeRegion: [region: PdfRectangle]
  editLink: [link: PdfPageLink]
  moveLink: [id: string, at: PdfPagePoint, revision: number, owner: unknown]
  removeLink: [link: PdfPageLink]
  moveText: [point: PdfPagePoint]
  copyText: []
  textSettled: []
  drawInk: [points: readonly PdfPoint[]]
  placeNote: [point: PdfPoint]
  selectAnnotation: [id: string, openPanel?: boolean]
  transformAnnotation: [id: string, bounds: PdfAnnotationBounds, angle: number, revision: number]
  moveStamp: [id: string, bounds: PdfAnnotationBounds, revision: number]
  editAnnotation: [annotation: PdfAnnotation]
  removeAnnotation: [annotation: PdfAnnotation]
  pickField: [id: string]
  releaseField: []
  selectObject: [id: string, openPanel: boolean, cell?: PdfTableCellPosition]
  editObject: [id: string, point?: PdfPagePoint]
  placementHover: [pageId: string, point?: PdfPagePoint]
  createObject: [input: PdfContentObjectInput, revision: number]
  transformObject: [id: string, bounds: PdfObjectBounds, revision: number, angle: number, owner: unknown]
  objectAction: [id: string, action: string]
  contextCommand: [commandId: string, params: unknown]
}>()

const { token } = theme.useToken()
const host = ref<HTMLDivElement>()
const surface = shallowRef<RenderSurface>()
const error = ref('')
const hoverLink = shallowRef<PdfPageLink>()
const hoverPoint = shallowRef<PdfPagePoint>()
const objectCursor = computed(() => {
  const point = hoverPoint.value
  if (!point || !painted.value || props.thumbnail) return undefined
  if (props.objectTool !== PDF_SELECT_OBJECT_TOOL) {
    if (props.objectTool || props.drawingRegion || props.annotationTool) return undefined
    if (props.filling) {
      const field = fieldAt(point)
      if (!field) return 'default'
      if (props.designingFields) return 'pointer'
      return field.readOnly ? 'default' : field.kind === PdfFieldKind.TEXT ? 'text' : 'pointer'
    }
    const hit = selectedAnnotationHit(point, 'mouse')
    if (hit) return hit.handle ? pdfResizeCursor(hit.handle, hit.item.frame?.angle ?? 0) : 'move'
    return stampAt(point) ? 'move' : undefined
  }
  const selected = props.selectedObject
  if (selected && !props.paintingFormat && !props.transformLocked) {
    const handle = objectControls.value && objectControlAt(objectControls.value, point)
    if (handle) return pdfResizeCursor(handle, selected.angle)
  }
  const object = hitContentObject(props.objects ?? [], point, props.width, props.height, props.page.rotation)
  if (props.page.elementStack && !props.paintingFormat && !props.placementSpec && annotationAt(point)) return 'pointer'
  if (!object && props.linkMovable && pdfLinkAt(props.links, point)) return 'move'
  return object ? (props.paintingFormat ? 'copy' : props.transformLocked ? 'pointer' : 'move') : 'default'
})
const textPlacementHover = computed(() => props.placementSpec && !props.backgroundPage && !props.thumbnail && painted.value ? props.palettePoint ?? hoverPoint.value : undefined)
function clearHover(): void { hoverPoint.value = undefined; hoverLink.value = undefined }
const pageMenu = shallowRef<{ current: () => boolean; point: PdfPagePoint; link?: PdfPageLink; copy?: boolean; annotation?: PdfAnnotation; object?: PdfContentObject }>()
const menuPosition = computed(() => {
  const point = pageMenu.value?.point
  return point && { left: `${point.x * 100}%`, top: `${point.y * 100}%` }
})
const contextMenu = computed(() => pdfContextGroups(props.contextItems ?? []))
const menuItems = computed<MenuItemType[]>(() => {
  const items: MenuItemType[] = []
  if (pageMenu.value?.copy) items.push({ key: 'copy', label: '复制文字' })
  const object = pageMenu.value?.object
  const objectEntries = object ? props.objectContextItems?.(object) ?? [] : []
  const addObject = (item: RibbonItem) => {
    if (item.children?.length) items.push({ key: item.id, label: item.title, disabled: item.disabled,
      children: item.children.map(child => ({ key: child.id, label: child.title, disabled: item.disabled || child.disabled })) })
    else items.push({ key: item.id, label: item.title, disabled: item.disabled, danger: item.commandId === PDF_WORKBENCH_ACTIONS.removeObject })
  }
  const quick = (item: RibbonItem) => item.id === 'pdf.context.copy-object' || item.id === 'pdf.context.cut-object'
  objectEntries.filter(quick).forEach(addObject)
  if (props.pasteObject && !props.pasteMenu?.hidden) items.push({ key: 'paste-object', label: props.pasteMenu?.title ?? '粘贴', disabled: props.pasteMenu?.disabled })
  const tiles = pdfQuickTiles([...items, ...contextMenu.value.quick])
  items.length = 0
  if (pageMenu.value?.copy && props.replaceTextSelection) items.push({ key: 'replace-text-selection', label: '查找或替换选中文字' })
  if (props.addTextMenu && !props.addTextMenu.hidden) addObject(props.addTextMenu)
  const format = (item: RibbonItem) => ['pdf.context.edit-text', 'pdf.context.edit-chart', 'pdf.context.replace-image', 'pdf.context.crop-image'].includes(item.id)
  const order = ['pdf.context.flip-image-horizontal', 'pdf.context.flip-image-vertical', 'pdf.context.arrange', 'pdf.context.front', 'pdf.context.back']
  const layout = (item: RibbonItem) => order.includes(item.id)
  objectEntries.filter(format).forEach(addObject)
  items.push(...contextMenu.value.format)
  objectEntries.filter(layout).sort((a, b) => (a.order ?? order.indexOf(a.id)) - (b.order ?? order.indexOf(b.id))).forEach(addObject)
  items.push(...contextMenu.value.layout)
  objectEntries.filter(item => !quick(item) && !format(item) && !layout(item)).forEach(addObject)
  if (pageMenu.value?.link) items.push({ key: 'edit', label: '编辑链接', disabled: !props.updateLink },
    { key: 'remove', label: '删除链接', danger: true, disabled: !props.removeLink })
  if (pageMenu.value?.annotation) items.push({ key: 'edit-annotation', label: '编辑批注', disabled: !props.updateAnnotation },
    { key: 'remove-annotation', label: '删除批注', danger: true, disabled: !props.removeAnnotation })
  items.push(...contextMenu.value.others)
  return [...tiles, ...items]
})
let active = true
const objectPointer = usePdfObjectPointer({
  placement: () => props.placementSpec,
  selection: () => props.objectSelection ?? [],
  selectGroup: ids => props.pickObjectGroup?.(ids) ?? false,
  marqueeEnabled: () => !!props.pickObjectGroup && !props.paintingFormat && !props.backgroundPage && !props.thumbnail,
  transformLocked: () => !!props.transformLocked || !!props.paintingFormat, tool: () => props.objectTool, objects: () => props.objects ?? [], selected: () => props.selectedObject,
  controls: () => objectControls.value, owner: () => props.interactionOwner ?? props.pdf, pageId: () => props.page.id,
  valid: currentInteraction,
  revision: () => props.revision, rotation: () => props.page.rotation, width: () => props.width, height: () => props.height,
  verticalText: () => !!props.verticalText,
  pageSize: () => props.page.rotation % 180 === 0 ? { width: props.page.width, height: props.page.height }
    : { width: props.page.height, height: props.page.width },
  select: (id, openPanel, cell) => props.pickObject ? props.pickObject(id, openPanel, cell) : emit('selectObject', id, openPanel, cell),
  create: (input, revision) => emit('createObject', input, revision),
  linkEnabled: () => !!props.linkMovable && !props.paintingFormat && !props.backgroundPage,
  linkAt: point => pdfLinkAt(props.links, point),
  selectedLink: () => props.selectedLinkId,
  selectLink: id => props.pickLink?.(id) === true,
  moveLink: (id, at, revision, owner) => commitPreview(linkRaster.takeFrame({ linkId: id, x: at.x, y: at.y }),
    revision, owner, () => props.selectedLinkId === id, () => emit('moveLink', id, at, revision, owner)),
  transform: transformObject,
})
const linkFrame = computed(() => {
  if (props.objectTool !== PDF_SELECT_OBJECT_TOOL || props.selectedObject || !props.selectedLinkId || !props.linkMovable) return
  const rect = objectPointer.linkPreview.value ?? props.links?.find(link => link.id === props.selectedLinkId)?.rectangle
  if (!rect) return
  const bounds = [rect.x, rect.y, rect.x + rect.width, rect.y + rect.height] as const
  return { bounds, controls: objectControlLayout(bounds, 0, props.width, props.height, props.viewportRegion, undefined, 'move-only') }
})
const pagePointer = usePdfPagePointer({
  context: () => ({ owner: props.interactionOwner ?? props.pdf, page: props.page, revision: props.revision,
    width: props.width, height: props.height, enabled: active && !props.thumbnail && !props.backgroundPage,
    region: props.drawingRegion, annotation: props.annotationTool, style: props.annotationStyle,
    marking: !!props.markingText, filling: !!props.filling, objectTool: props.objectTool,
    stampMovable: !!props.stampMovable, annotationTransformable: !!props.annotationTransformable, startText: props.startText }),
  valid: context => currentInteraction(context.owner, context.revision, context.page.id),
  selectedAnnotation: () => props.selectedAnnotation?.id, stampAt,
  annotationHit: selectedAnnotationHit,
  applyAnnotation: (id, placement, revision) => commitPreview(annotationRaster.takeFrame({ annotationId: id, ...placement }),
    revision, props.interactionOwner ?? props.pdf, () => props.selectedAnnotation?.id === id,
    () => emit('transformAnnotation', id, placement.bounds, placement.angle, revision)),
  selectStamp: id => pickAnnotation(id, false),
  placeRegion: region => emit('placeRegion', region),
  moveStamp: (id, bounds, revision) => commitPreview(annotationRaster.takeFrame({ annotationId: id, bounds, angle: props.selectedAnnotation?.frame?.angle ?? 0 }),
    revision, props.interactionOwner ?? props.pdf, () => props.selectedAnnotation?.id === id, () => emit('moveStamp', id, bounds, revision)),
  moveText: point => emit('moveText', point), textSettled: () => emit('textSettled'),
  drawInk: points => emit('drawInk', points), placeNote: point => emit('placeNote', point),
})
const { draggedRegion, inkPreview, stampPreview } = pagePointer
function currentInteraction(owner: unknown, revision: number, pageId: string): boolean {
  try {
    return active && !props.thumbnail && props.pdf.getRevision() === revision
      && props.interactionCurrent?.(owner, revision, pageId) !== false
  } catch { return false }
}
const annotationPlacement = computed(() => {
  const item = props.selectedAnnotation
  if (!props.annotationTransformable || !item || item.stampTransformable === false || item.noteTransformable === false || item.parentId
    || item.visible === false || item.readOnly || item.locked || props.objectTool || props.filling) return
  return pagePointer.annotationPreview.value ?? { bounds: stampPreview.value ?? item.frame?.bounds ?? item.bounds, angle: item.frame?.angle ?? 0 }
})
const annotationControls = computed(() => {
  const frame = annotationPlacement.value
  if (frame) return objectControlLayout(frame.bounds, frame.angle, props.width, props.height, props.viewportRegion)
})
function selectedAnnotationHit(point: PdfPagePoint, pointerType: string) {
  const controls = annotationControls.value, item = props.selectedAnnotation
  if (!item || !controls) return
  const handle = objectControlAt(controls, point, pointerType)
  if (handle || item.kind !== PdfAnnotationType.STAMP && annotationAt(point)?.id === item.id) {
    return { item, handle }
  }
}
const rotationSide = shallowRef<'top' | 'bottom' | 'inset'>()
const objectControls = computed(() => {
  const object = props.selectedObject, preview = objectPointer.preview.value
  if (!object || props.objectTool !== PDF_SELECT_OBJECT_TOOL) return undefined
  return objectControlLayout(preview?.bounds ?? object.bounds, preview?.angle ?? object.angle, props.width, props.height, props.viewportRegion, rotationSide.value,
    object.kind === PdfObjectKind.DIVIDER ? 'divider' : object.kind === PdfObjectKind.TABLE || object.body?.kind === PdfObjectKind.TABLE ? 'table' : 'object')
})
watch(objectControls, controls => { rotationSide.value = controls?.rotation?.side }, { flush: 'sync', immediate: true })
watch([() => props.interactionOwner, () => props.pdf, () => props.page.id, () => props.selectedObject?.id, () => props.objectTool], () => { rotationSide.value = undefined })
const pageActivation = createPdfPageActivation()
let releasePageActivation: (() => void) | undefined
let menuGeneration = 0

function menuOwner(element: HTMLElement): () => boolean {
  const generation = ++menuGeneration, pdf = props.pdf, owner = props.interactionOwner, pageId = props.page.id
  const document = element.ownerDocument, revision = props.revision
  return () => active && !props.thumbnail && generation === menuGeneration && props.pdf === pdf
    && props.interactionOwner === owner && props.page.id === pageId && props.revision === revision && !props.backgroundPage
    && element.isConnected && element.ownerDocument === document && currentInteraction(owner ?? pdf, revision, pageId)
}

watch([() => props.interactionOwner, () => props.pdf, () => props.page.id, () => props.width, () => props.height, () => props.thumbnail], () => {
  menuGeneration++
  pageActivation.cancel()
  releasePageActivation?.()
}, { flush: 'sync' })

function activatePointer(event: PointerEvent): void {
  const element = pdfPointerElement(event.currentTarget)
  if (!active || props.thumbnail || !event.isPrimary || event.button !== 0 || !element) return
  if (!props.backgroundPage) { onPointerDown(event, element); return }
  if (!props.activatePage || !painted.value) return
  const activate = props.activatePage, pageId = props.page.id, pdf = props.pdf, owner = props.interactionOwner
  releasePageActivation?.()
  const document = element.ownerDocument
  const lifetime = bindPdfPointerLifetime(element, () => { pageActivation.cancel(); release() })
  const release = () => {
    lifetime.release()
    document.removeEventListener('pointerup', finish, true)
    document.removeEventListener('pointercancel', finish, true)
    if (releasePageActivation === release) releasePageActivation = undefined
  }
  const finish = (end: PointerEvent) => { if (end.pointerId === event.pointerId) { pageActivation.end(end.pointerId); release() } }
  releasePageActivation = release
  document.addEventListener('pointerup', finish, true)
  document.addEventListener('pointercancel', finish, true)
  void pageActivation.begin(event.pointerId, () => activate(pageId), () => {
    if (active && lifetime.current() && props.pdf === pdf && props.interactionOwner === owner
      && props.page.id === pageId && !props.backgroundPage) onPointerDown(event, element)
  }).catch(() => { /* Input owner rejected the page change. */ }).finally(release)
}

function pointAt(event: MouseEvent, element: HTMLElement): PdfPagePoint | undefined {
  const bounds = element.getBoundingClientRect()
  if (![event.clientX, event.clientY, bounds.left, bounds.top, bounds.width, bounds.height].every(Number.isFinite)
    || bounds.width <= 0 || bounds.height <= 0) return
  return { x: (event.clientX - bounds.left) / bounds.width, y: (event.clientY - bounds.top) / bounds.height }
}

function contains({ x, y, width, height }: PdfRectangle, point: PdfPagePoint): boolean {
  return point.x >= x && point.x < x + width && point.y >= y && point.y < y + height
}

function linkAt(event: MouseEvent): PdfPageLink | undefined {
  const element = pdfPointerElement(event.currentTarget)
  if (!painted.value || !props.links?.length || !element) return
  const point = pointAt(event, element)
  return point && pdfLinkAt(props.links, point)
}

function fieldAt(point: PdfPagePoint): PdfFormField | undefined {
  const fields = props.formFields ?? []
  for (let index = fields.length - 1; index >= 0; index--) {
    const field = fields[index]!, [x, y, right, bottom] = field.bounds
    if (point.x >= x && point.x <= right && point.y >= y && point.y <= bottom) return field
  }
}

function annotationAt(point: PdfPagePoint) {
  const annotations = props.annotations ?? [], objects = props.objects ?? []
  const note = hitPdfAnnotation(annotations, [point.x, point.y], props.page, props.width, props.height)
  if (!note || !props.page.elementStack) return note
  const object = hitContentObject(objects, point, props.width, props.height, props.page.rotation)
  if (!object) return note
  return pdfAnnotationAboveContent(props.page.elementStack, objects, annotations, object, note) ? note : undefined
}

function stampAt(point: PdfPagePoint): PdfAnnotation | undefined {
  if (!props.stampMovable || !props.annotations?.length) return
  const annotation = annotationAt(point)
  if (annotation?.kind === PdfAnnotationType.STAMP) return annotation
}

function onPointerDown(event: PointerEvent, element: HTMLElement): void {
  if (!active || props.thumbnail || props.backgroundPage || !event.isPrimary || event.button !== 0 || !painted.value) return
  if (!currentInteraction(props.interactionOwner ?? props.pdf, props.revision, props.page.id)) return
  const point = pointAt(event, element)
  if (!point) return
  cancelPointer()
  menuGeneration++
  pageMenu.value = undefined
  if (props.paintingFormat && props.objectTool === PDF_SELECT_OBJECT_TOOL) {
    const target = hitContentObject(props.objects ?? [], point, props.width, props.height, props.page.rotation)
    event.preventDefault()
    if (target) {
      const cell = tableCellAtPoint(target, point, props.width, props.height, props.page.rotation)
      if (target.body?.kind !== PdfObjectKind.TABLE || cell) emit('selectObject', target.id, false, cell)
    }
    return
  }
  if (props.placementSpec && event.pointerType === 'touch') return
  if (props.page.elementStack && props.objectTool === PDF_SELECT_OBJECT_TOOL && !props.placementSpec) {
    const controls = objectControls.value
    const handle = !props.transformLocked && controls && objectControlAt(controls, point, event.pointerType)
    const annotation = !handle && annotationAt(point)
    if (annotation) {
      event.preventDefault()
      pickAnnotation(annotation.id, false)
      return
    }
  }
  if (props.objectTool && objectPointer.start(event, element, point)) return
  if (props.filling) {
    event.preventDefault()
    const field = fieldAt(point)
    if (field) { emit('pickField', field.id); return }
    emit('releaseField')
    return
  }
  pagePointer.start(event, element, point)
}

function updateHover(event: PointerEvent): void {
  const element = pdfPointerElement(event.currentTarget)
  if (event.pointerType === 'touch' || !event.isPrimary || !element) { clearHover(); return }
  const point = pointAt(event, element)
  if (!point || point.x < 0 || point.x > 1 || point.y < 0 || point.y > 1) { clearHover(); return }
  hoverPoint.value = point
  hoverLink.value = !props.hand && !props.drawingRegion && !props.annotationTool && !props.markingText && !props.filling && !props.objectTool ? linkAt(event) : undefined
}

function onPointerMove(event: PointerEvent): void {
  if (objectPointer.move(event)) return
  if (!pagePointer.move(event) && event.isPrimary) updateHover(event)
}

function onPointerUp(event: PointerEvent): void {
  if (objectPointer.end(event)) { updateHover(event); return }
  pagePointer.end(event)
}

function cancelPointer(pointerId?: number): void {
  pagePointer.cancel(pointerId)
  objectPointer.cancel(pointerId)
}

function cancelTouchInteraction(): void {
  pageActivation.cancel()
  releasePageActivation?.()
  cancelPointer()
  clearHover()
  menuGeneration++
  pageMenu.value = undefined
}
function touchEditAt(event: PointerEvent): boolean {
  const element = host.value?.parentElement
  if (!element || !(event.target instanceof element.ownerDocument.defaultView!.Node) || !element.contains(event.target)) return false
  const point = pointAt(event, element)
  if (!point) return false
  if (props.objectTool === PDF_SELECT_OBJECT_TOOL) {
    const controls = objectControls.value
    return !!(controls && objectControlAt(controls, point, 'touch')
      || props.page.elementStack && annotationAt(point)
      || hitContentObject(props.objects ?? [], point, props.width, props.height, props.page.rotation)
      || props.linkMovable && pdfLinkAt(props.links ?? [], point))
  }
  return !!(props.objectTool && !props.placementSpec || props.markingText || props.annotationTool || props.drawingRegion
    || props.filling && fieldAt(point) || selectedAnnotationHit(point, 'touch') || stampAt(point))
}
defineExpose({ cancelTouchInteraction, touchEditAt })

function lostPointerCapture(event: PointerEvent): void { objectPointer.lost(event); pagePointer.cancel(event.pointerId) }

function pickAnnotation(id: string, openPanel: boolean): boolean {
  if (props.pickAnnotation) return props.pickAnnotation(id, openPanel)
  emit('selectAnnotation', id, openPanel)
  return true
}

function onPageClick(event: MouseEvent): void {
  if (props.hand || !pagePointer.acceptClick(event) || props.drawingRegion || props.annotationTool || props.markingText || props.filling || props.objectTool) return
  const link = linkAt(event)
  if (link && !props.followDisabled?.(link.target)) { emit('followLink', link.id, event); return }
  const element = pdfPointerElement(event.currentTarget)
  if (props.annotations?.length && element) {
    const at = pointAt(event, element)
    const annotation = at && annotationAt(at)
    if (annotation) pickAnnotation(annotation.id, true)
  }
}

async function openPageMenu(event: MouseEvent): Promise<void> {
  const element = pdfPointerElement(event.currentTarget)
  if (!element || props.thumbnail) return
  const current = menuOwner(element), pageId = props.page.id, point = pointAt(event, element)
  if (props.backgroundPage) {
    event.preventDefault()
    event.stopPropagation()
    if (!props.activatePage || !await props.activatePage(pageId)) return
  }
  if (!current() || props.backgroundPage) return
  if (props.drawingRegion || props.selectionRegion || props.annotationTool || props.filling) return
  if (point && props.objectTool === PDF_SELECT_OBJECT_TOOL) {
    const annotation = props.page.elementStack && props.editableAnnotations && annotationAt(point)
    if (annotation) {
      event.preventDefault(); event.stopPropagation(); pageMenu.value = { current, point, annotation }
      return
    }
    const object = hitContentObject(props.objects ?? [], point, props.width, props.height, props.page.rotation)
    const link = !object && props.editableLinks ? pdfLinkAt(props.links, point) : undefined
    if (object || link || props.pasteObject || props.addTextMenu && !props.addTextMenu.hidden || contextMenu.value.available) {
      event.preventDefault(); event.stopPropagation(); pageMenu.value = { current, point, object, link }
    }
    return
  }
  if (props.objectTool) return
  const link = props.editableLinks && point ? pdfLinkAt(props.links, point) : undefined
  const copy = point && props.textSelection?.some(rectangle => contains(rectangle, point))
  const annotation = point && props.editableAnnotations && props.annotations && annotationAt(point)
  if (!point || (!link && !copy && !annotation && !props.pasteObject && (!props.addTextMenu || props.addTextMenu.hidden) && !contextMenu.value.available)) return
  event.preventDefault()
  event.stopPropagation()
  pageMenu.value = { current, point, link, copy, annotation: annotation || undefined }
}

async function editTextObject(event: MouseEvent): Promise<void> {
  const element = pdfPointerElement(event.currentTarget)
  if (!event.isTrusted || props.objectTool !== PDF_SELECT_OBJECT_TOOL || !element) return
  const pageId = props.page.id
  if (props.backgroundPage) {
    event.preventDefault()
    if (!props.activatePage || !await props.activatePage(pageId)) return
  }
  if (props.backgroundPage || props.page.id !== pageId || !currentInteraction(props.interactionOwner ?? props.pdf, props.revision, pageId)) return
  const point = pointAt(event, element)
  if (point && props.page.elementStack && annotationAt(point)) return
  const object = point && hitContentObject(props.objects ?? [], point, props.width, props.height, props.page.rotation)
  if (object?.kind === PdfObjectKind.TEXT || object?.chart || object?.body) { event.preventDefault(); emit('editObject', object.id, point) }
}

async function openLinkMenu(link: PdfPageLink, event: KeyboardEvent): Promise<void> {
  const element = pdfPointerElement(event.currentTarget)
  if (!element || props.thumbnail || !props.editableLinks || props.drawingRegion || props.selectionRegion) return
  event.preventDefault()
  event.stopPropagation()
  const current = menuOwner(element)
  if (props.backgroundPage && (!props.activatePage || !await props.activatePage(props.page.id))) return
  if (!current() || props.backgroundPage || !props.editableLinks || props.drawingRegion || props.selectionRegion
    || !props.links?.some(candidate => candidate.id === link.id)) return
  const { x, y, width, height } = link.rectangle
  pageMenu.value = { current, point: { x: x + width / 2, y: y + height / 2 }, link }
}

function runPageMenu(action: string | number): void {
  const menu = pageMenu.value
  pageMenu.value = undefined
  if (!menu?.current()) return
  const extension = contextMenu.value.actions.get(String(action))
  if (extension) {
    const invocation = pdfContextInvocation(extension)
    if (menu && invocation) emit('contextCommand', invocation.commandId, invocation.params)
    return
  }
  if (action === 'add-text' && props.addTextMenu) {
    const invocation = ribbonInvocation(props.addTextMenu)
    if (invocation) emit('contextCommand', invocation.commandId, invocation.params ?? { pageId: props.page.id })
    return
  }
  if (action === 'paste-object' && menu && props.pasteObject && !props.pasteMenu?.disabled && !props.pasteMenu?.hidden) {
    const invocation = props.pasteMenu ? ribbonInvocation(props.pasteMenu) : { commandId: PDF_WORKBENCH_ACTIONS.paste, params: undefined }
    if (invocation) emit('contextCommand', invocation.commandId, invocation.params ?? { pageId: props.page.id, at: [menu.point.x, menu.point.y] })
    return
  }
  if (menu?.object && props.objectTool === PDF_SELECT_OBJECT_TOOL) { emit('objectAction', menu.object.id, String(action)); return }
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

watch([() => props.interactionOwner, () => props.pdf, () => props.page, () => props.revision, () => props.drawingRegion, () => props.editableLinks,
  () => props.annotationTool, () => props.markingText, () => props.editableAnnotations, () => props.stampMovable, () => props.filling, () => props.objectTool,
  () => props.backgroundPage], () => {
  clearHover()
  pageMenu.value = undefined
  cancelPointer()
}, { flush: 'sync' })
// Updating extension state invalidates menu keys, never an unrelated drag or ink stroke.
watch(contextMenu, () => { pageMenu.value = undefined }, { flush: 'sync' })
watch(() => props.transformLocked, locked => { if (locked) objectPointer.cancel() }, { flush: 'sync' })
watch(() => props.textSelection?.length, count => {
  const menu = pageMenu.value
  if (!count && menu?.copy) {
    pageMenu.value = menu.link || menu.annotation || menu.object ? { ...menu, copy: false } : undefined
  }
})
watch([() => props.width, () => props.height], () => objectPointer.cancel())

// The wrapper keeps zoom and layout in CSS pixels. Limit the backing store and
// PDF raster independently so a large page at high zoom cannot allocate both at full size.
const displayDpr = ref(1)
watch([host, () => !!props.thumbnail], ([element, thumbnail], _, cleanup) => {
  const win = element?.ownerDocument.defaultView
  if (!win || thumbnail) return
  // Univer engine.ts _matchMediaHandler: CSS dimensions need not change when
  // the window moves to another monitor. Re-arm for the new resolution.
  let query: MediaQueryList | undefined
  const update = () => {
    const ratio = win.devicePixelRatio || 1
    if (query && displayDpr.value === ratio) return
    query?.removeEventListener('change', update)
    displayDpr.value = ratio
    query = win.matchMedia?.(`(resolution: ${displayDpr.value}dppx)`)
    query?.addEventListener('change', update)
  }
  update()
  // A viewport resize may arrive before the media query change, or be
  // the only notification when display metrics are overridden.
  win.addEventListener('resize', update)
  cleanup(() => {
    query?.removeEventListener('change', update)
    win.removeEventListener('resize', update)
  })
})
const nativeGeometry = computed(() => {
  const targetDpr = props.thumbnail ? 1 : Math.min(2, displayDpr.value)
  const maxPixels = props.thumbnail ? 24_000 : 3_000_000
  const maxSide = props.thumbnail ? 180 : 3072
  const scale = Math.min(targetDpr, maxSide / Math.max(props.width, props.height), Math.sqrt(maxPixels / props.width / props.height))
  const width = Math.max(1, Math.floor(props.width * scale))
  const height = Math.max(1, Math.floor(props.height * scale))
  const pageSide = props.page.rotation % 180 === 0 ? props.page.width : props.page.height
  const dpi = Math.max(1, Math.min(216, Math.floor(width * 72 / pageSide)))
  return { width, height, dpi }
})
// Read the whole prop update before rendering. Width/height and preview can
// change together, so a synchronous preview watcher can freeze the new DPI.
const geometry = shallowRef(nativeGeometry.value)
watch([nativeGeometry, () => props.zoomPreview, () => props.pdf, () => props.page.id, () => props.interactionOwner],
  ([next, preview, pdf, pageId, owner], [, , oldPdf, oldId, oldOwner]) => {
    if (!preview || pdf !== oldPdf || pageId !== oldId || owner !== oldOwner) geometry.value = next
  }, { flush: 'pre' })
const canvasStyle = computed(() => ({
  width: `${geometry.value.width}px`,
  height: `${geometry.value.height}px`,
  transform: `scale(${props.width / geometry.value.width}, ${props.height / geometry.value.height})`,
}))

const raster = usePdfPageRaster({
  editingTextBoxId: () => props.editingTextBoxId, editingContentObjectId: () => props.editingContentObjectId,
  editingContentObjectBody: () => props.editingContentObjectBody,
  editingContentObjectBounds: () => props.editingContentObjectBounds,
  pdf: () => props.pdf, page: () => props.page, owner: () => props.interactionOwner ?? props.pdf,
  revision: () => props.revision, dpi: () => geometry.value.dpi,
  includeAnnotations: () => props.includeAnnotations ?? true, queue: () => props.queue,
  preload: () => !!props.preload, thumbnail: () => !!props.thumbnail, background: () => !!(props.thumbnail || props.backgroundPage), enabled: () => !!surface.value,
  ownerDocument: () => host.value?.ownerDocument,
})
const painted = computed(() => !!raster.frame.value)
const loading = raster.loading
const previewContext = {
  pdf: () => props.pdf, page: () => props.page, owner: () => props.interactionOwner ?? props.pdf,
  revision: () => props.revision, dpi: () => geometry.value.dpi, width: () => props.width, height: () => props.height,
  includeAnnotations: () => props.includeAnnotations ?? true, ready: () => painted.value,
  queue: () => props.queue, ownerDocument: () => host.value?.ownerDocument,
}
const objectRaster = usePdfObjectPreview({
  ...previewContext,
  enabled: () => !props.thumbnail && props.objectTool === PDF_SELECT_OBJECT_TOOL && !props.transformLocked && !props.paintingFormat,
  selected: () => props.selectedObject, preview: () => objectPointer.preview.value, pressedImage: () => objectPointer.pressedImage.value,
  translationSource: () => objectPointer.activeHandle.value ? undefined : raster.currentCanvas(),
})
const linkRaster = usePdfLinkPreview({
  ...previewContext,
  enabled: () => !!props.linkMovable && !props.backgroundPage && !props.thumbnail && props.objectTool === PDF_SELECT_OBJECT_TOOL && !props.paintingFormat,
  rectangle: () => props.links?.find(item => item.id === props.selectedLinkId)?.rectangle,
  translationSource: raster.currentCanvas,
  selected: () => props.selectedLinkId, preview: () => objectPointer.linkPreview.value,
})
const annotationRaster = usePdfAnnotationPreview({
  ...previewContext,
  enabled: () => !props.thumbnail && !props.backgroundPage && !props.objectTool && !props.filling &&
    (!!props.annotationTransformable || props.selectedAnnotation?.kind === PdfAnnotationType.STAMP && !!props.stampMovable),
  selected: () => props.selectedAnnotation,
  translationSource: () => pagePointer.activeHandle.value ? undefined : raster.currentCanvas(),
  preview: () => stampPreview.value ? { bounds: stampPreview.value, angle: props.selectedAnnotation?.frame?.angle ?? 0 } : pagePointer.annotationPreview.value,
})

function transformObject(id: string, bounds: PdfObjectBounds, revision: number, angle: number, owner: unknown): void {
  commitPreview(objectRaster.takeFrame({ objectId: id, bounds, angle }), revision, owner, () => props.selectedObject?.id === id, () => {
    if (props.applyObjectTransform) return props.applyObjectTransform(id, bounds, revision, angle, owner)
    emit('transformObject', id, bounds, revision, angle, owner)
  })
}

// All canvas edit handlers publish synchronously. retain checks the new revision
// before taking ownership, including when an event was vetoed or cancelled.
function commitPreview(completed: ReturnType<typeof objectRaster.takeFrame>, revision: number, owner: unknown,
  selected: () => boolean, commit: () => void | boolean): void {
  const pdf = props.pdf, page = props.page, width = props.width, height = props.height, dpi = geometry.value.dpi
  let retained = false
  try {
    if (commit() !== false && completed && active && props.pdf === pdf && props.page.id === page.id
      && (props.interactionOwner ?? props.pdf) === owner && props.width === width && props.height === height
      && geometry.value.dpi === dpi && selected()) {
      retained = raster.retain(completed, revision + 1)
    }
  } finally {
    if (completed && !retained) completed.canvas.width = completed.canvas.height = 1
  }
}

watch(textPlacementHover, point => emit('placementHover', props.page.id, point))
watch(painted, ready => { if (!ready) { clearHover(); cancelPointer() } }, { flush: 'sync' })

const annotationLayer = createPdfPreviewLayer()
function paint(current: RenderSurface): void {
  const base = raster.frame.value
  if (!base) {
    annotationLayer.clear()
    current.resize(1, 1, 1)
    current.render({ width: 1, height: 1, background: '#fff', commands: [] })
    return
  }
  const { width, height } = geometry.value
  current.resize(width, height, 1)
  const previewRaster = objectRaster.frame.value ?? annotationRaster.frame.value ?? linkRaster.frame.value
  const commands: DrawCommand[] = [{
    kind: 'image', source: previewRaster?.canvas ?? base.canvas, sourceVersion: previewRaster?.version ?? base.version, x: 0, y: 0, width, height,
  }]
  if (previewRaster?.overlay) {
    const { canvas, overlay } = previewRaster
    commands.push({ ...overlay, matrix: { a: width / canvas.width, b: 0, c: 0, d: height / canvas.height, e: 0, f: 0 } })
  }
  if (props.thumbnail && props.viewportRegion) {
    const { x, y, width: w, height: h } = props.viewportRegion
    // The inset keeps the outline visible even when the entire page is in view.
    const stroke = Math.min(2 * width / props.width, w * width, h * height)
    commands.push({ kind: 'rect', x: x * width + stroke / 2, y: y * height + stroke / 2,
      width: Math.max(0, w * width - stroke), height: Math.max(0, h * height - stroke),
      fill: interactionTint(token.value.colorPrimary, .20), stroke: token.value.colorPrimary, strokeWidth: stroke })
  }
  const fill = interactionTint(token.value.colorWarning, 0.38)
  for (const rectangle of props.highlights ?? []) {
    commands.push({ kind: 'rect', x: rectangle.x * width, y: rectangle.y * height,
      width: rectangle.width * width, height: rectangle.height * height, fill, clip: { x: 0, y: 0, width, height } })
  }
  const paths: PdfPreviewPath[] = []
  const collect = (path: PdfPreviewPath) => { paths.push(path) }
  const marker = props.markingText ? props.annotationStyle : undefined
  if (marker && props.markerKind) {
    appendPdfMarkerPreview(commands, props.markerKind, props.textSelection ?? [], marker, props.page, width, height, props.width, collect)
  } else {
    const selectionFill = interactionTint(token.value.colorPrimary, .29)
    for (const rectangle of props.textSelection ?? []) {
      commands.push({ kind: 'rect', x: rectangle.x * width, y: rectangle.y * height,
        width: rectangle.width * width, height: rectangle.height * height, fill: selectionFill, clip: { x: 0, y: 0, width, height } })
    }
  }
  const marquee = objectPointer.marquee.value
  const region = marquee ? { x: marquee.box[0], y: marquee.box[1], width: marquee.box[2] - marquee.box[0], height: marquee.box[3] - marquee.box[1] }
    : draggedRegion.value ?? props.selectionRegion
  const regionColor = props.drawingRegion === 'redact' ? token.value.colorError : token.value.colorPrimary
  if (region) commands.push({ kind: 'rect', x: region.x * width, y: region.y * height, width: region.width * width,
    height: region.height * height, fill: interactionTint(regionColor, 0.17), stroke: regionColor,
    strokeWidth: 2, clip: { x: 0, y: 0, width, height } })
  for (const mark of props.redactionMarks ?? []) {
    commands.push({ kind: 'rect', x: mark.x * width, y: mark.y * height, width: mark.width * width, height: mark.height * height,
      fill: interactionTint(token.value.colorError, mark === props.selectedRedaction ? .20 : .08), stroke: token.value.colorError,
      strokeWidth: mark === props.selectedRedaction ? 3 : 2, clip: { x: 0, y: 0, width, height } })
  }
  const selected = annotationControls.value ? undefined : stampPreview.value ?? props.selectedAnnotation?.bounds
  if (!annotationControls.value && !stampPreview.value && props.selectedAnnotation?.frame) {
    const points = pdfAnnotationOutline(props.selectedAnnotation.frame, width, height)
    for (const [index, [x1, y1]] of points.entries()) {
      const [x2, y2] = points[(index + 1) % points.length]!
      commands.push({ kind: 'line', x1, y1, x2, y2, color: token.value.colorPrimary, width: 2,
        clip: { x: 0, y: 0, width, height } })
    }
  } else if (selected) {
    const [left, top, right, bottom] = selected
    commands.push({ kind: 'rect', x: left * width, y: top * height, width: (right - left) * width, height: (bottom - top) * height,
      fill: 'transparent', stroke: token.value.colorPrimary, strokeWidth: 2, clip: { x: 0, y: 0, width, height } })
  }
  const ink = inkPreview.value, style = props.annotationStyle
  if (ink && style) appendPdfInkPreview(commands, ink, style, props.page, width, height, props.width, collect)
  if (host.value) annotationLayer.append(commands, paths, host.value.ownerDocument, width, height)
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
  if (props.objectTool === PDF_SELECT_OBJECT_TOOL && (marquee || (props.objectSelection?.length ?? 0) > 1)) {
    const hits = new Set(marquee?.ids ?? props.objectSelection?.map(item => item.id))
    for (const object of props.objects ?? []) {
      if (hits.has(object.id)) commands.push(...objectFrameCommands(object.bounds, object.angle, width, height,
        token.value.colorPrimary, token.value.colorBgContainer, width / props.width, false))
    }
  }
  const objectPreview = objectPointer.preview.value
  const pageWidth = props.page.rotation % 180 === 0 ? props.page.width : props.page.height
  const pageHeight = props.page.rotation % 180 === 0 ? props.page.height : props.page.width
  const spec = props.placementSpec
  const bounds = spec && (objectPreview?.bounds ?? (textPlacementHover.value &&
    pdfPlacementBounds(spec, textPlacementHover.value, pageWidth, pageHeight, undefined, props.page.rotation)))
  if (spec && bounds) {
    commands.push(...pdfPlacementPreview(spec, bounds, width, height, width / props.width, width / pageWidth, token.value.colorPrimary,
      interactionTint(token.value.colorPrimary, .06), interactionTint(token.value.colorPrimary, spec.kind === PdfObjectKind.TEXT ? .85 : .4), props.page.rotation))
  } else if (objectPreview && !objectPreview.moving) {
    commands.push(...objectDraftCommands(objectPreview.bounds, objectPreview.kind, objectPreview.flipX, width, height,
      token.value.colorPrimary, interactionTint(token.value.colorPrimary, .14)))
  } else if (props.selectedObject && props.objectTool === PDF_SELECT_OBJECT_TOOL) {
    const bounds = objectPreview?.bounds ?? props.selectedObject.bounds
    const object = objectPreview ? { ...props.selectedObject, angle: objectPreview.angle } : props.selectedObject
    if (props.selectedCell) commands.push(...tableCellFrameCommands(object, bounds, props.selectedCell, width, height, props.page.rotation,
      token.value.colorPrimary, interactionTint(token.value.colorPrimary, .12)))

  }
  current.render({ width, height, background: '#fff', commands })
}

watch([() => geometry.value.width, () => geometry.value.height, () => props.highlights, () => props.viewportRegion, () => token.value.colorWarning, () => token.value.colorBgContainer,
  draggedRegion, objectPointer.marquee, () => props.objectSelection, () => props.selectionRegion, () => props.textSelection, () => token.value.colorPrimary, () => token.value.colorError, inkPreview,
  () => props.redactionMarks, () => props.selectedRedaction, stampPreview,
  () => props.annotationTransformable, () => props.markerKind, () => props.markingText, () => props.annotationStyle, () => props.selectedAnnotation, () => props.filling, () => props.formFields, () => props.activeFieldId, () => props.fieldFrames,
  raster.frame, () => props.placementSpec, () => props.verticalText, textPlacementHover, objectPointer.preview, objectRaster.frame, annotationRaster.frame, linkRaster.frame, () => props.transformLocked, () => props.selectedObject, () => props.selectedCell, () => props.objectTool], () => {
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
  annotationLayer.clear()
  surface.value?.dispose()
})
</script>

<template>
  <div class="pdf-page-canvas" :class="{ 'has-link': hoverLink && !followDisabled?.(hoverLink.target), 'is-drawing-link': drawingRegion === 'link', 'is-drawing-form': drawingRegion === 'form', 'is-drawing-redaction': drawingRegion === 'redact', 'is-selecting-text': !!startText, 'is-annotating': !!annotationTool,
    'is-pending-placement': !!placementSpec, 'is-object-tool': !!objectTool, 'is-object-drawing': objectTool && objectTool !== PDF_SELECT_OBJECT_TOOL }" :aria-busy="loading"
    :data-pdf-find-highlights="highlights?.length || undefined" :data-pdf-text-selection="textSelection?.length || undefined" :data-pdf-annotation-tool="annotationTool"
    :data-pdf-object-tool="objectTool ?? undefined" :data-pdf-selected-object="selectedObject?.id" :data-pdf-selection-count="objectSelection?.length"
    :data-pdf-selected-link="linkFrame && selectedLinkId" :data-pdf-link-frame="linkFrame && JSON.stringify(linkFrame.bounds)"
    :data-pdf-annotation-controls="annotationControls ? JSON.stringify(annotationControls) : undefined"
    :data-pdf-object-controls="objectControls ? JSON.stringify(objectControls) : undefined"
    :data-pdf-link-preview="linkRaster.frame.value ? JSON.stringify(linkRaster.frame.value.transform) : undefined"
    :data-pdf-annotation-preview="annotationRaster.frame.value ? JSON.stringify(annotationRaster.frame.value.transform) : undefined"
    :data-pdf-object-preview="objectRaster.frame.value ? JSON.stringify(objectRaster.frame.value.transform) : undefined"
    :data-pdf-viewport-region="viewportRegion ? JSON.stringify(viewportRegion) : undefined"
    :data-pdf-redaction-marks="redactionMarks?.length || undefined"
    :style="{ width: `${width}px`, height: `${height}px`, cursor: objectPointer.cursor.value ?? objectCursor }"
    @pointerdown="activatePointer" @pointermove="onPointerMove" @pointerup="onPointerUp" @pointerleave="clearHover(); pagePointer.leave($event)"
    @pointercancel="cancelPointer($event.pointerId)" @lostpointercapture="lostPointerCapture"
    @click="onPageClick" @dblclick="editTextObject" @contextmenu="openPageMenu">
    <div ref="host" class="pdf-raster" :style="canvasStyle" />
    <div v-if="loading && !painted && !thumbnail" class="pdf-raster-state" role="status" aria-label="正在绘制 PDF 页面"><Spin /></div>
    <Alert v-if="(error || raster.error.value || objectRaster.error.value || annotationRaster.error.value || linkRaster.error.value) && !thumbnail" class="pdf-raster-error" type="error" :title="error || raster.error.value || objectRaster.error.value || annotationRaster.error.value || linkRaster.error.value" show-icon />
    <PdfPageLinkFocus v-if="painted && links?.length && !drawingRegion && !selectionRegion && !annotationTool && !markingText && !filling && !objectTool" :links="links" :page-number="pageNumber" :editable="editableLinks" :follow-disabled="followDisabled" :interaction-owner="interactionOwner" :revision="revision"
      @follow="(id, event) => emit('followLink', id, event)" @menu="openLinkMenu" />
    <Dropdown v-if="editableLinks || textSelection?.length || editableAnnotations || objectTool === PDF_SELECT_OBJECT_TOOL || pasteObject || (addTextMenu && !addTextMenu.hidden) || contextMenu.available" :open="!!pageMenu" :trigger="['click']" placement="bottomLeft" auto-focus destroy-on-hidden
      :menu="{ items: menuItems, onClick: ({ key }) => runPageMenu(key) }" @open-change="open => { if (!open) pageMenu = undefined }">
      <span class="pdf-page-menu-anchor" :style="menuPosition" tabindex="-1" />
    </Dropdown>
    <slot :text-backdrop-id="raster.frame.value?.editingContentObjectId ?? raster.frame.value?.editingTextBoxId" />
    <PdfTransformControls v-if="painted && linkFrame" :controls="linkFrame.controls" :dpr="displayDpr"
      :region="viewportRegion" :bounds="linkFrame.bounds" :angle="0" :handles="false" :color="token.colorPrimary" :paper="token.colorBgContainer" />
    <PdfTransformControls v-if="painted && annotationControls && annotationPlacement" :controls="annotationControls" :active="pagePointer.activeHandle.value" :dpr="displayDpr"
      :region="viewportRegion" :bounds="annotationPlacement.bounds" :angle="annotationPlacement.angle"
      :color="token.colorPrimary" :paper="token.colorBgContainer" :handles="true" />
    <PdfTransformControls v-if="painted && objectControls && (!objectPointer.preview.value || objectPointer.preview.value.moving)" :controls="objectControls" :active="objectPointer.activeHandle.value" :dpr="displayDpr"
      :region="viewportRegion" :bounds="objectPointer.preview.value?.bounds ?? selectedObject!.bounds" :angle="objectPointer.preview.value?.angle ?? selectedObject!.angle"
      :color="token.colorPrimary" :paper="token.colorBgContainer" :handles="!transformLocked && !paintingFormat" />
  </div>
</template>

<style scoped>
.pdf-page-canvas { position: relative; flex: none; overflow: hidden; background: white; }
.pdf-page-canvas.is-selecting-text { cursor: text; touch-action: none; user-select: none; }
.pdf-page-canvas.has-link { cursor: pointer; }
.pdf-page-canvas.is-drawing-link, .pdf-page-canvas.is-drawing-form, .pdf-page-canvas.is-drawing-redaction, .pdf-page-canvas.is-annotating, .pdf-page-canvas.is-object-drawing { cursor: crosshair; touch-action: none; user-select: none; }
.pdf-page-canvas.is-object-tool { touch-action: none; user-select: none; }
.pdf-page-canvas.is-pending-placement { touch-action: pan-x pan-y pinch-zoom; }
.pdf-page-menu-anchor { position: absolute; width: 1px; height: 1px; pointer-events: none; }
.pdf-raster { position: absolute; inset: 0 auto auto 0; transform-origin: top left; }
.pdf-raster-state { position: absolute; inset: 0; display: grid; place-items: center; pointer-events: none; }
.pdf-raster-error { position: absolute; inset: 12px 12px auto; color: v-bind('token.colorErrorText'); }
</style>
