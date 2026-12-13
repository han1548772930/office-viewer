import { hitSheetImageCropControls, sheetImageCropControlPane, sheetImageCropGripCommands, sheetImageCropMaskCommands, sheetImageCropWindowHit } from '../../features/sheet-images/sheet-image-crop-controls.ts'
import { SheetImageCanvasHostKey, type SheetImagePopupTransform } from './sheet-image-canvas-host.ts'
import { flipSheetFloatingImage, resetSheetFloatingImageSize, sheetImagePopupPosition } from '../../features/sheet-images/sheet-image-popup.ts'
import { SheetImageOpacityKey } from './sheet-image-opacity-key.ts'
import { SheetImageSavePreviewKey, sheetImageSavePreviewCommands } from './sheet-image-save-preview.ts'
import { computed, inject, nextTick, onActivated, onDeactivated, onUnmounted, ref, shallowRef, watch } from 'vue'
import type { SheetFloatingImage, SheetImageResource } from '../../domain/sheet-images.ts'
import type { SheetDrawingAffineGeometry } from '../../domain/sheet-drawings.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { drawingAffineFrame, drawingAffinePoint } from '../../domain/drawing-affine.ts'
import type { IRotationHandleObstacle, IRotationHandlePlacement } from '../../rendering/drawing-transformer-rotation.ts'
import { hitSheetDrawingControlPanes, sheetDrawingControlCommands, sheetDrawingControlPanes, type SheetDrawingControlPane } from '../../features/sheet-drawings/sheet-drawing-controls.ts'
import { sheetDrawingPointerFrame } from '../../features/sheet-drawings/sheet-drawing-pointer.ts'
import { sheetDrawingPaneLayouts, sheetDrawingWorldPoint } from '../../features/sheet-drawings/sheet-drawing-viewport.ts'
import { drawingGroupFrame, drawingGroupFrameDelta, transformDrawingGeometry } from '../../features/drawing-groups/drawing-group-geometry.ts'
import type { GridViewport, SpreadsheetGeometry, SpreadsheetRenderSheet } from '../../rendering/spreadsheet/layout.ts'
import { hitSheetFloatingImage, moveSheetImage, rotateSheetImage, sheetImageDrawCommands, sheetImageGeometryRange, sheetImagePaneLayouts, visibleSheetImageResources,
  type SheetImageInteractionHandle } from '../../features/sheet-images/sheet-image-layout.ts'
import { SheetImageRenderCache } from '../../features/sheet-images/sheet-image-render-cache.ts'
import { canEditProtectedRanges, canEditWorksheetProtection, canViewProtectedRanges, canViewWorksheetProtection } from '../../features/sheet-protection/range-protection.ts'
import { sheetImageCropTargetMatches } from '../../features/sheet-images/sheet-image-crop-target.ts'
import { cropSheetImageToPreset, SHEET_IMAGE_CROP_PRESETS, type SheetImageCropType } from '../../features/sheet-images/sheet-image-crop.ts'
import { dragSheetImageCrop, moveSheetImageCropWindow, sheetImageUncroppedFrame, sheetImageUncroppedDrawingGeometry, SHEET_IMAGE_CROP_OPERATIONS,
  type SheetImageCropOperation, type SheetImageCropResult } from '../../features/sheet-images/sheet-image-crop-session.ts'
import { sheetImageDrawingGeometry, sheetImageFrame, sheetImageWithFrame, sheetImageWithDrawingGeometry } from '../../features/sheet-images/sheet-image-placement.ts'
import type { SheetImageCommandInput } from '../../features/sheet-images/sheet-image-commands.ts'
import { sheetImageSelectionBounds, transformSheetImageSelection } from '../../features/sheet-images/sheet-image-selection.ts'
import type { SheetDrawingMoveDirection } from '../../domain/sheet-drawings.ts'
import { sheetDrawingMoveDirectionForKey } from '../../features/drawing-groups/drawing-group-move.ts'
import { sheetDrawingKeyboardAllowed } from '../../features/sheet-drawings/sheet-drawing-keyboard.ts'

interface ImageCanvasContext {
  geometry(): SpreadsheetGeometry
  viewport(): GridViewport
  sheet(): SpreadsheetRenderSheet
  selectedId(): string | undefined
  selectedIds?(): readonly string[]
  drawingOrder?(): readonly string[]
  drawingPreview?(id: string): SheetDrawingAffineGeometry | undefined
  selectionControls?(): boolean
  popupSize(): { width: number; height: number }
  rtl(): boolean
  controlObstacles?(): readonly IRotationHandleObstacle[]
  hitAllowed?(id: string, position: { x: number; y: number }): boolean
  visible?(id: string): boolean
  revision(): number | undefined
  unitId?(): string | undefined
  generation?(): number | undefined
  userId(): string
  editing(): boolean
  composing(): boolean
  painter(): boolean
  color(): string
  background(): string
  select(id?: string, additive?: boolean, preserve?: boolean): void
  edit(id: string, row?: number, column?: number): void
  update(id: string, image: SheetFloatingImage, expectedRevision?: number): void
  updateBatch(images: SheetFloatingImage[], expectedRevision?: number): void
  nudge?(ids: readonly string[], direction: SheetDrawingMoveDirection, step: 1 | 10, expectedRevision?: number): boolean
  remove(id: string): void
  removeMany(ids: string[]): void
  focus(): void
  crop(id: SheetImageCropOperation, input: SheetImageCommandInput): void
  render(): void
}
interface ImageGesture {
  image: SheetFloatingImage
  preview: SheetFloatingImage
  pointerId: number
  start: { x: number; y: number }
  worldStart: { x: number; y: number }
  frame: SheetDrawingAffineGeometry
  pane: Pick<SheetDrawingControlPane, 'frozenX' | 'frozenY' | 'sheetOriginX' | 'sheetOriginY'>
  cursor: string
  handle?: SheetImageInteractionHandle
  center: { x: number; y: number }
  sheetId: string
  sheet: SpreadsheetRenderSheet
  revision?: number
  userId: string
  unitId?: string
  generation?: number
  selection: string[]
  signature: string
  zoom: number
  viewport: GridViewport
  geometry: SpreadsheetGeometry
  cropping?: boolean
  movingCropWindow?: boolean
  images?: SheetFloatingImage[]
  previews?: SheetFloatingImage[]
  signatures?: Map<string, string>
}
interface ImageCropSession {
  cropType: SheetImageCropType; signal?: AbortSignal; owner: object
  original: SheetFloatingImage; baseline: SheetFloatingImage; preview: SheetFloatingImage; signature: string
  sheet: SpreadsheetRenderSheet; revision?: number; generation?: number; unitId?: string; userId: string; changed: boolean
}
export function useSheetImageCanvas(context: ImageCanvasContext) {
  const canvasHost = inject(SheetImageCanvasHostKey, undefined)
  const opacityPreview = inject(SheetImageOpacityKey, undefined)
  const savePreview = inject(SheetImageSavePreviewKey, undefined)
  const imageError = ref(''), imageVersion = ref(0), gesture = shallowRef<ImageGesture>(), cropSession = shallowRef<ImageCropSession>()
  const rotationSides = new Map<string, IRotationHandlePlacement['side']>()
  let active = true, disposed = false
  const cache = new SheetImageRenderCache(() => { if (active && !disposed) { imageError.value = cache.errors[0]?.message ?? ''; imageVersion.value++; context.render() } },
    message => { if (active && !disposed) imageError.value = message })
  const visible = (row: number, column: number) => {
    const sheet = context.sheet(), user = context.userId(), merge = context.geometry().mergeAt(row, column)
    const range = merge ? { startRow: merge.startRow, endRow: merge.endRow, startCol: merge.startColumn, endCol: merge.endColumn }
      : { startRow: row, endRow: row, startCol: column, endCol: column }
    return canViewWorksheetProtection(sheet, user) && canViewProtectedRanges(sheet, [range], user)
  }
  const floatingVisible = (image: SheetFloatingImage) => image.visible !== false && (context.visible?.(image.id) ?? true) && canViewWorksheetProtection(context.sheet(), context.userId())
    && canViewProtectedRanges(context.sheet(), [sheetImageGeometryRange(context.geometry(), image)], context.userId())
  const selectedIds = computed(() => context.selectedIds?.() ?? (context.selectedId() ? [context.selectedId()!] : []))
  const selectedImages = computed(() => selectedIds.value.flatMap(id => {
    const image = context.sheet().images?.find(image => image.id === id)
    return image && floatingVisible(image) ? [image] : []
  }))
  const galleryResource = shallowRef<SheetImageResource>()
  const gallerySource = computed(() => {
    void imageVersion.value
    return galleryResource.value && cache.gallerySource(galleryResource.value)
  })
  const galleryFailed = computed(() => {
    void imageVersion.value
    return Boolean(galleryResource.value && cache.status(galleryResource.value)?.phase === 'error')
  })
  const resources = computed(() => [...(galleryResource.value ? [galleryResource.value] : []),...visibleSheetImageResources(context.geometry(), context.viewport(), visible, canViewWorksheetProtection(context.sheet(), context.userId()), floatingVisible),
    ...(cropSession.value && floatingVisible(cropSession.value.original) ? [cropSession.value.preview.resource] : [])])
  const backgroundConfig = computed(() => canViewWorksheetProtection(context.sheet(), context.userId()) ? context.sheet().backgroundImage : undefined)
  watch([resources, backgroundConfig], ([value, background]) => { if (active && !disposed) { cache.sync(value, background); imageError.value = cache.errors[0]?.message ?? '' } }, { immediate: true })
  const layouts = computed(() => {
    const order = context.drawingOrder?.(), ranks = new Map(order?.map((id, index) => [id, index]) ?? [])
    const preview = opacityPreview?.current(context.sheet().id, context.userId())
    const images = (context.sheet().images ?? []).filter(floatingVisible).map(image => {
      const external = context.drawingPreview?.(image.id)
      const drawing = gesture.value?.previews?.find(preview => preview.id === image.id) ?? (gesture.value?.image.id === image.id ? gesture.value.preview
        : cropSession.value?.original.id === image.id ? cropSession.value.preview : external ? sheetImageWithDrawingGeometry(image, external, context.geometry()) : image)
      return preview?.drawingId === image.id ? { ...drawing, opacity: preview.opacity } : drawing
    })
    if (order) images.sort((left, right) => (ranks.get(left.id) ?? order.length) - (ranks.get(right.id) ?? order.length))
    return sheetImagePaneLayouts(context.geometry(), context.viewport(), images)
  })
  const selectionLayouts = computed(() => {
    if (selectedImages.value.length < 2) return []
    const images = selectedImages.value.map(image => gesture.value?.previews?.find(preview => preview.id === image.id) ?? image),
      bounds = sheetImageSelectionBounds(images, context.geometry()), selection: SheetFloatingImage = { ...images[0]!,
        id: '__sheet_image_selection__', anchorType: '2', absolutePosition: { left: bounds.left, top: bounds.top },
        size: { width: bounds.width, height: bounds.height }, crop: undefined, drawingGeometry: undefined, rotation: 0, flipX: false, flipY: false }
    return sheetImagePaneLayouts(context.geometry(), context.viewport(), [selection])
  })
  const controlImages = computed(() => cropSession.value ? [cropSession.value.preview] : selectedImages.value.map(image =>
    gesture.value?.previews?.find(preview => preview.id === image.id) ?? (gesture.value?.image.id === image.id ? gesture.value.preview : image)))
  const controlPanes = computed(() => {
    if (context.selectionControls?.() === false || !controlImages.value.length) return []
    const frames = controlImages.value.map(image => sheetImageDrawingGeometry(image, context.geometry())),
      frame = frames.length === 1 ? frames[0]! : drawingGroupFrame(frames)
    if (cropSession.value) return sheetDrawingPaneLayouts(context.geometry(), context.viewport(), frame, true).map(pane => sheetImageCropControlPane(pane, context.viewport().zoom))
    return sheetDrawingControlPanes(context.geometry(), context.viewport(), frame, { previousSides: rotationSides,
      allowedHandle: handle => handle !== 'rotate' || !cropSession.value, obstacles: context.controlObstacles?.() })
  })
  const sceneOptions = computed(() => {
    void imageVersion.value
    const viewport = context.viewport()
    const crop = cropSession.value && isCropCurrent(cropSession.value) ? cropSession.value : undefined, controls = context.selectionControls?.() !== false,
      multiple = controls && selectedImages.value.length > 1,
      imageCommands = sheetImageDrawCommands(crop ? layouts.value.filter(layout => layout.image.id !== crop.original.id) : layouts.value,
        resource => cache.get(resource))
    if (controls && !crop) {
      if (multiple) for (const image of controlImages.value) for (const pane of sheetDrawingControlPanes(context.geometry(), viewport, sheetImageDrawingGeometry(image, context.geometry()),
        { allowedHandle: () => false })) imageCommands.push(...sheetDrawingControlCommands(pane.controls, context.color(), context.background(), false))
      for (const pane of controlPanes.value) imageCommands.push(...sheetDrawingControlCommands(pane.controls, context.color(), context.background(), selectedEditable.value))
    }
    if (crop) {
      const frame = sheetImageUncroppedFrame(crop.preview, context.geometry()),
        sourceImage: SheetFloatingImage = { ...crop.preview, anchorType: '2', absolutePosition: { left: frame.left, top: frame.top },
          size: { width: frame.width, height: frame.height }, crop: undefined,
          drawingGeometry: sheetImageUncroppedDrawingGeometry(crop.preview, context.geometry()) },
        sourceLayouts = sheetImagePaneLayouts(context.geometry(), viewport, [sourceImage])
      imageCommands.push(...sheetImageDrawCommands(sourceLayouts, resource => cache.get(resource)))
      for (const pane of controlPanes.value) {
        imageCommands.push(...sheetImageCropMaskCommands(pane.controls))
        if (selectedEditable.value && !gesture.value?.cropping) imageCommands.push(...sheetImageCropGripCommands(pane.controls))
      }
    }
    const mark = savePreview?.range(context.sheet().id, context.userId())
    if (mark && canViewWorksheetProtection(context.sheet(), context.userId())
      && canViewProtectedRanges(context.sheet(), [mark], context.userId())) {
      imageCommands.push(...sheetImageSavePreviewCommands(context.geometry(), viewport, mark))
    }
    return { imageSource: (resource: Parameters<SheetImageRenderCache['get']>[0]) => cache.get(resource),
      imageStatus: (resource: Parameters<SheetImageRenderCache['status']>[0]) => cache.status(resource),
      imageVisible: visible,
      backgroundImageSource: cache.backgroundSource(context.geometry(), viewport, canViewWorksheetProtection(context.sheet(), context.userId()) ? context.sheet().backgroundImage : undefined),
      backgroundImageVersion: cache.backgroundVersion,
      imageCommands }
  })
  const menuPosition = computed(() => {
    if (gesture.value || context.editing() || context.composing() || context.painter() || context.selectionControls?.() === false) return undefined
    const id = context.selectedId(), viewport = context.viewport(), layout = selectionLayouts.value[0] ?? layouts.value.find(item => item.image.id === id)
    if (!layout) return undefined
    if (!cropSession.value && selectedIds.value.length === 1) {
      const geometry = context.geometry()
      return sheetImagePopupPosition(layouts.value.filter(item => item.image.id === id), {
        width: viewport.width, height: viewport.height, insetX: geometry.headerWidth + geometry.frozenWidth * viewport.zoom,
        insetY: geometry.headerHeight + geometry.frozenHeight * viewport.zoom }, context.popupSize(), context.rtl())
    }
    return { left: Math.max(44, Math.min(viewport.width - 300, Math.max(layout.bounds.x, layout.clip.x))),
      top: Math.max(26, Math.min(viewport.height - 36, Math.max(layout.bounds.y, layout.clip.y) - 34)) }
  })
  const selectedEditable = computed(() => {
    const images = selectedImages.value
    return images.length > 0 && images.length === selectedIds.value.length && canEditWorksheetProtection(context.sheet(), context.userId())
      && images.every(image => image.selectable !== false && floatingVisible(image) && canEditProtectedRanges(context.sheet(), [sheetImageGeometryRange(context.geometry(), image)], context.userId()))
  })
  function applyPopupTransform(id: string, action: SheetImagePopupTransform): void {
    if (!active || disposed || gesture.value || cropSession.value || context.editing() || context.composing() || context.painter()
      || context.selectionControls?.() === false || !selectedEditable.value || selectedIds.value.length !== 1 || context.selectedId() !== id) return
    const image = selectedImages.value[0]
    if (!image || image.id !== id) return
    try {
      if (canvasHost?.transform({ unitId: context.unitId?.(), sheetId: context.sheet().id, imageId: id,
        expectedRevision: context.revision(), expectedHistoryGeneration: context.generation?.() }, action)) return
      const updated = action === 'reset' ? resetSheetFloatingImageSize(image, context.geometry())
        : flipSheetFloatingImage(image, action === 'flipH', action === 'flipV')
      if (updated !== image) context.updateBatch([updated], context.revision())
    } catch (reason) { imageError.value = reason instanceof Error ? reason.message : '图片变换失败。' }
  }
  function isCurrent(state: ImageGesture): boolean {
    const current = context.sheet().images?.find(image => image.id === state.image.id)
    const viewport = context.viewport()
    return active && !disposed && !context.editing() && !context.composing() && !context.painter()
      && context.sheet() === state.sheet && context.sheet().id === state.sheetId && context.revision() === state.revision
      && context.userId() === state.userId && context.geometry() === state.geometry
      && context.unitId?.() === state.unitId && context.generation?.() === state.generation
      && JSON.stringify(selectedIds.value) === JSON.stringify(state.selection)
      && (['zoom', 'scrollLeft', 'scrollTop', 'width', 'height', 'headerWidth', 'headerHeight'] as const).every(key => viewport[key] === state.viewport[key])
      && JSON.stringify(current) === state.signature
      && (!state.images || state.images.every(image => JSON.stringify(context.sheet().images?.find(current => current.id === image.id)) === state.signatures?.get(image.id))
        && state.images.length === selectedIds.value.length && state.images.every(image => selectedIds.value.includes(image.id)))
      && selectedEditable.value
  }
  function cancel(): void {
    const state = gesture.value
    if (state?.cropping && cropSession.value) cropSession.value = { ...cropSession.value, preview: state.image,
      changed: JSON.stringify(state.image) !== JSON.stringify(cropSession.value.baseline) }
    gesture.value = undefined; context.render()
  }
  function cancelCrop(): void { cropSession.value = undefined; if (gesture.value?.cropping) gesture.value = undefined; context.render() }
  function isCropCurrent(state: ImageCropSession): boolean {
    const image = context.sheet().images?.find(image => image.id === state.original.id)
    return active && !disposed && !context.editing() && !context.composing() && !context.painter()
      && context.sheet() === state.sheet && context.revision() === state.revision && context.userId() === state.userId
      && context.unitId?.() === state.unitId && context.generation?.() === state.generation
      && !state.signal?.aborted && context.selectedId() === state.original.id && selectedIds.value.length === 1 && selectedIds.value[0] === state.original.id
      && context.selectionControls?.() !== false && JSON.stringify(image) === state.signature && floatingVisible(state.original)
      && canEditWorksheetProtection(context.sheet(), context.userId()) && canEditProtectedRanges(context.sheet(), [sheetImageGeometryRange(context.geometry(), state.original)], context.userId())
  }
  watch(() => cropSession.value?.owner, (_owner, _previous, onCleanup) => {
    const current = cropSession.value, signal = current?.signal
    if (!current) return
    const release = canvasHost?.bindCrop(() => {
      const session = cropSession.value
      if (session?.owner !== current.owner || !isCropCurrent(session)) return undefined
      return { imageId: session.original.id, sheetId: session.sheet.id, owner: session.owner }
    })
    const abort = () => { if (cropSession.value?.owner === current.owner) cancelCrop() }
    signal?.addEventListener('abort', abort, { once: true })
    onCleanup(() => { release?.(); signal?.removeEventListener('abort', abort) })
  }, { flush: 'sync' })
  function closeCrop(isCancel = false): void {
    const state = cropSession.value
    if (!state || !isCropCurrent(state)) { cancelCrop(); return }
    context.crop(SHEET_IMAGE_CROP_OPERATIONS.close, { isCancel, imageId: state.original.id, unitId: state.unitId,
      sheetId: state.sheet.id, expectedRevision: state.revision, expectedHistoryGeneration: state.generation })
  }
  function operateImageCrop(id: SheetImageCropOperation, input: SheetImageCommandInput = {}): SheetImageCropResult {
    const existing = cropSession.value, closing = id === SHEET_IMAGE_CROP_OPERATIONS.close
    const imageId = closing ? existing?.original.id : input.imageId ?? input.drawingId ?? context.selectedId()
    if (!imageId || !sheetImageCropTargetMatches({ imageId, sheetId: context.sheet().id, unitId: context.unitId?.(),
      revision: context.revision(), generation: context.generation?.() }, input)) return { handled: false }
    if (closing) {
      if (!existing) return { handled: false }
      const current = isCropCurrent(existing)
      cancelCrop()
      if (!current) return { handled: false }
      return { handled: true, image: existing.changed && !input.isCancel ? cloneModel(existing.preview) : undefined, expectedRevision: existing.revision }
    }
    if (id !== SHEET_IMAGE_CROP_OPERATIONS.open && id !== SHEET_IMAGE_CROP_OPERATIONS.auto) return { handled: false }
    const original = context.sheet().images?.find(image => image.id === imageId)
    if (!original || original.selectable === false || selectedIds.value.length > 1 || gesture.value || !active || disposed
      || context.editing() || context.composing() || context.painter() || context.selectionControls?.() === false) return { handled: false }
    const range = sheetImageGeometryRange(context.geometry(), original)
    if (!floatingVisible(original) || !canEditWorksheetProtection(context.sheet(), context.userId())
      || !canEditProtectedRanges(context.sheet(), [range], context.userId())) return { handled: false }
    if (existing && (!isCropCurrent(existing) || existing.original.id !== imageId)) return { handled: false }
    const cropType = id === SHEET_IMAGE_CROP_OPERATIONS.open ? '0' : input.cropType
    const preset = SHEET_IMAGE_CROP_PRESETS.find(item => item.value === cropType)
    if (!preset) return { handled: false }
    const baseline = existing?.baseline ?? sheetImageWithFrame(original, sheetImageFrame(original, context.geometry()), context.geometry())
    const source = existing?.preview ?? baseline, preview = preset.ratio ? cropSheetImageToPreset(source, context.geometry(), preset.ratio) : source
    const owner = {}, state: ImageCropSession = { original: cloneModel(original), baseline, preview, signature: JSON.stringify(original),
      cropType: preset.value, signal: input.signal ?? existing?.signal, owner, sheet: context.sheet(), revision: context.revision(),
      unitId: context.unitId?.(), generation: context.generation?.(), userId: context.userId(), changed: JSON.stringify(preview) !== JSON.stringify(baseline) }
    cropSession.value = state
    if (context.selectedId() !== imageId) context.select(imageId)
    void nextTick(() => {
      if (cropSession.value?.owner !== owner) return
      if (!isCropCurrent(state)) { cancelCrop(); return }
      context.focus(); context.render()
    })
    context.render()
    return { handled: true }
  }
  function pointerHit(position: { x: number; y: number }, pointerType?: string) {
    const controls = context.selectionControls?.() !== false && selectedEditable.value
    const control = !controls ? undefined : cropSession.value ? hitSheetImageCropControls(controlPanes.value, position, pointerType)
      : hitSheetDrawingControlPanes(controlPanes.value, position, pointerType)
    if (control) {
      const pane = control.layout, image = controlImages.value.find(image => image.id === context.selectedId()) ?? controlImages.value[0]!
      return { handle: control.handle, cursor: control.cursor, pane, selection: controlImages.value.length > 1,
        layout: { image, rect: { x: 0, y: 0, width: pane.frame.width, height: pane.frame.height }, matrix: pane.frame.matrix,
          bounds: pane.bounds, clip: pane.clip, frozenX: pane.frozenX, frozenY: pane.frozenY } }
    }
    const body = hitSheetFloatingImage(cropSession.value ? layouts.value.filter(layout => layout.image.id === cropSession.value!.original.id) : layouts.value,
      position.x, position.y)
    return body ? { ...body, pane: undefined, cursor: undefined, selection: false } : undefined
  }
  function begin(position: { x: number; y: number }, event: PointerEvent): boolean {
    if (!active || disposed || context.editing() || context.composing() || context.painter() || event.button !== 0 && event.button !== 2) return false
    const cropping = cropSession.value
    if (cropping && !isCropCurrent(cropping)) cancelCrop()
    const hit = pointerHit(position, event.pointerType)
    if (cropSession.value && !hit) {
      closeCrop(); event.preventDefault(); event.stopPropagation(); return true
    }
    if (!hit) { if (context.selectedId()) context.select(); return false }
    const selectedControl = hit.selection, picked = selectedControl
      ? selectedImages.value.find(image => image.id === context.selectedId()) ?? selectedImages.value[0]! : hit.layout.image,
      range = sheetImageGeometryRange(context.geometry(), picked)
    if (!hit.handle && !cropSession.value && context.hitAllowed?.(picked.id, position) === false) return false
    if (!canViewProtectedRanges(context.sheet(), [range], context.userId())) return true
    const additive = !hit.handle && !cropSession.value && (event.shiftKey || event.ctrlKey || event.metaKey)
    context.select(picked.id, additive, !additive && selectedIds.value.includes(picked.id))
    event.preventDefault(); event.stopPropagation()
    if (additive) return true
    if (event.button !== 0 || !canEditWorksheetProtection(context.sheet(), context.userId()) || !canEditProtectedRanges(context.sheet(), [range], context.userId())) return true
    const image = cloneModel(picked), images = !cropSession.value && selectedIds.value.length > 1 && selectedIds.value.includes(picked.id)
      ? selectedImages.value.map(cloneModel) : undefined
    if (images && (!selectedEditable.value || images.length !== selectedIds.value.length)) return true
    const pane = hit.pane ?? { frozenX: hit.layout.frozenX, frozenY: hit.layout.frozenY,
      sheetOriginX: context.geometry().sheetOriginX, sheetOriginY: context.geometry().sheetOriginY }
    const movingCropWindow = Boolean(cropSession.value && !hit.handle && controlPanes.value.some(item => sheetImageCropWindowHit(item, position)))
    gesture.value = { image, preview: image, movingCropWindow, pointerId: event.pointerId, start: position, handle: hit.handle,
      worldStart: sheetDrawingWorldPoint(context.viewport(), position, pane), frame: sheetImageDrawingGeometry(image, context.geometry()), pane, cursor: hit.cursor ?? 'move',
      center: hit.layout.matrix ? drawingAffinePoint(hit.layout.matrix, hit.layout.rect.x + hit.layout.rect.width / 2, hit.layout.rect.y + hit.layout.rect.height / 2)
        : { x: hit.layout.rect.x + hit.layout.rect.width / 2, y: hit.layout.rect.y + hit.layout.rect.height / 2 },
      sheetId: context.sheet().id, sheet: context.sheet(), revision: context.revision(), userId: context.userId(), unitId: context.unitId?.(), generation: context.generation?.(),
      selection: images ? images.map(image => image.id) : [picked.id],
      signature: cropSession.value?.signature ?? JSON.stringify(picked), zoom: context.viewport().zoom,
      viewport: { ...context.viewport() }, geometry: context.geometry(), cropping: Boolean(cropSession.value), images,
      signatures: images ? new Map(images.map(image => [image.id, JSON.stringify(image)])) : undefined }
    if (cropSession.value) context.render()
    return true
  }
  function preview(state: ImageGesture, position: { x: number; y: number }, event: PointerEvent): SheetFloatingImage {
    if (state.cropping && state.movingCropWindow) return moveSheetImageCropWindow(state.image, context.geometry(),
      (position.x - state.start.x) / state.zoom, (position.y - state.start.y) / state.zoom)
    if (state.cropping) return dragSheetImageCrop(state.image, context.geometry(), (position.x - state.start.x) / state.zoom,
      (position.y - state.start.y) / state.zoom, state.handle === 'rotate' ? undefined : state.handle)
    if (state.handle === 'rotate') {
      const start = Math.atan2(state.start.y - state.center.y, state.start.x - state.center.x),
        end = Math.atan2(position.y - state.center.y, position.x - state.center.x), delta = ((end - start) * 180 / Math.PI + 540) % 360 - 180
      return rotateSheetImage(context.geometry(), state.image, delta, event.shiftKey)
    }
    if (!state.handle) return moveSheetImage(context.geometry(), state.image, (position.x - state.start.x) / state.zoom, (position.y - state.start.y) / state.zoom)
    const frame = sheetDrawingPointerFrame(state.frame, state.worldStart, sheetDrawingWorldPoint(state.viewport, position, state.pane), state.handle,
      { keepRatio: state.image.keepRatio, shiftKey: event.shiftKey, altKey: event.altKey })
    if (frame === state.frame) return state.image
    return state.image.drawingGeometry ? sheetImageWithDrawingGeometry(state.image, frame, context.geometry())
      : sheetImageWithFrame(state.image, drawingAffineFrame(frame), context.geometry())
  }
  function move(position: { x: number; y: number }, event: PointerEvent): boolean {
    const state = gesture.value
    if (!state || state.pointerId !== event.pointerId) return false
    if (!isCurrent(state)) { cancel(); return true }
    try {
      const previews = selectionPreview(state, position, event), next = previews?.find(image => image.id === state.image.id) ?? preview(state, position, event)
      gesture.value = { ...state, preview: next, previews }; imageError.value = ''
      if (state.cropping && cropSession.value) cropSession.value = { ...cropSession.value, preview: next, changed: JSON.stringify(next) !== JSON.stringify(cropSession.value.baseline) }
    } catch (reason) { imageError.value = reason instanceof Error ? reason.message : '图片变换失败。'; cancel() }
    event.preventDefault(); context.render(); return true
  }
  function end(position: { x: number; y: number }, event: PointerEvent): boolean {
    const state = gesture.value
    if (!state || state.pointerId !== event.pointerId) return false
    const current = isCurrent(state)
    gesture.value = undefined
    const dragged = Math.hypot(position.x - state.start.x, position.y - state.start.y) >= 2
    if ((!current || !dragged || event.type !== 'pointerup') && state.cropping && cropSession.value) cropSession.value = { ...cropSession.value, preview: state.image,
      changed: JSON.stringify(state.image) !== JSON.stringify(cropSession.value.baseline) }
    if (event.type === 'pointerup' && current && dragged) {
      try {
        const previews = selectionPreview(state, position, event), next = previews?.find(image => image.id === state.image.id) ?? preview(state, position, event)
        if (!isCurrent(state)) return true
        if (state.cropping && cropSession.value) cropSession.value = { ...cropSession.value, preview: next, changed: JSON.stringify(next) !== JSON.stringify(cropSession.value.baseline) }
        else if (previews) { if (JSON.stringify(previews) !== JSON.stringify(state.images)) context.updateBatch(previews, state.revision) }
        else if (JSON.stringify(next) !== JSON.stringify(state.image)) context.update(state.image.id, next, state.revision)
      } catch (reason) { imageError.value = reason instanceof Error ? reason.message : '图片变换失败。' }
    }
    context.render(); return true
  }
  function editAt(position: { x: number; y: number }, floatingOnly = false): boolean {
    if (!active || disposed || context.editing() || context.composing() || context.painter()) return false
    if (cropSession.value) { closeCrop(); return true }
    const hit = hitSheetFloatingImage(layouts.value, position.x, position.y)
    if (hit && context.hitAllowed?.(hit.layout.image.id, position) !== false) { context.select(hit.layout.image.id); context.edit(hit.layout.image.id); return true }
    const cell = !floatingOnly && context.geometry().hitTest(position.x, position.y, context.viewport())
    if (cell && cell.kind === 'cell') {
      const image = context.sheet().cells[cell.key]?.image
      if (image && visible(cell.row, cell.column)) { context.edit(image.id, cell.row, cell.column); return true }
    }
    return false
  }
  function selectAt(position: { x: number; y: number }): boolean {
    if (!active || disposed || context.editing() || context.composing() || context.painter()) return false
    if (cropSession.value) { closeCrop(); return true }
    const id = hitIdAt(position)
    if (!id) return false
    context.select(id, false, selectedIds.value.includes(id)); return true
  }
  function hitIdAt(position: { x: number; y: number }): string | undefined {
    const hit = hitSheetFloatingImage(layouts.value, position.x, position.y)
    return hit && context.hitAllowed?.(hit.layout.image.id, position) !== false ? hit.layout.image.id : undefined
  }
  function selectionPreview(state: ImageGesture, position: { x: number; y: number }, event: PointerEvent): SheetFloatingImage[] | undefined {
    if (!state.images) return undefined
    const frames = state.images.map(image => sheetImageDrawingGeometry(image, context.geometry())), frame = drawingGroupFrame(frames),
      preview = sheetDrawingPointerFrame(frame, state.worldStart, sheetDrawingWorldPoint(state.viewport, position, state.pane), state.handle,
        { group: true, shiftKey: event.shiftKey, altKey: event.altKey }), delta = drawingGroupFrameDelta(frame, preview)
    if (preview === frame) return state.images
    return state.images.map((image, index) => sheetImageWithDrawingGeometry(image, transformDrawingGeometry(frames[index]!, delta), context.geometry()))
  }
  function keydown(event: KeyboardEvent): boolean {
    if (!active || disposed || !sheetDrawingKeyboardAllowed(event) || context.editing() || context.composing() || context.painter()) return false
    const id = context.selectedId(), image = context.sheet().images?.find(item => item.id === id)
    if (!id || !image) return false
    const crop = cropSession.value
    if (crop) {
      if (event.key === 'Escape' || event.key === 'Enter') closeCrop(event.key === 'Escape')
      else if (['ArrowLeft', 'ArrowRight', 'ArrowUp', 'ArrowDown'].includes(event.key) && !event.ctrlKey && !event.metaKey && !event.altKey) {
        if (!isCropCurrent(crop)) cancelCrop()
        else {
          const step = event.shiftKey ? 10 : 1, next = dragSheetImageCrop(crop.preview, context.geometry(),
            event.key === 'ArrowLeft' ? -step : event.key === 'ArrowRight' ? step : 0, event.key === 'ArrowUp' ? -step : event.key === 'ArrowDown' ? step : 0)
          cropSession.value = { ...crop, preview: next, changed: JSON.stringify(next) !== JSON.stringify(crop.baseline) }; context.render()
        }
      } else return false
      event.preventDefault(); event.stopPropagation(); return true
    }
    if (event.key === 'Escape') { if (gesture.value) cancel(); else context.select() }
    else if ((event.key === 'Delete' || event.key === 'Backspace') && !event.ctrlKey && !event.metaKey && !event.altKey) {
      if (selectedEditable.value) { if (selectedImages.value.length > 1) context.removeMany([...selectedIds.value]); else context.remove(id) }
    }
    else if (event.key === 'Enter') { if (selectedEditable.value && selectedImages.value.length === 1) context.edit(id) }
    else if (['ArrowLeft', 'ArrowRight', 'ArrowUp', 'ArrowDown'].includes(event.key) && !event.ctrlKey && !event.metaKey && !event.altKey) {
      if (!selectedEditable.value) { event.preventDefault(); event.stopPropagation(); return true }
      if (gesture.value) { event.preventDefault(); event.stopPropagation(); return true }
      const step = event.shiftKey ? 10 : 1, direction = sheetDrawingMoveDirectionForKey(event.key)
      if (direction !== undefined && context.nudge?.(selectedIds.value, direction, step, context.revision())) {
        event.preventDefault(); event.stopPropagation(); return true
      }
      const dx = event.key === 'ArrowLeft' ? -step : event.key === 'ArrowRight' ? step : 0, dy = event.key === 'ArrowUp' ? -step : event.key === 'ArrowDown' ? step : 0
      if (selectedImages.value.length > 1) context.updateBatch(transformSheetImageSelection(selectedImages.value, context.geometry(), dx, dy), context.revision())
      else context.update(id, moveSheetImage(context.geometry(), image, dx, dy), context.revision())
    } else return false
    event.preventDefault(); event.stopPropagation(); return true
  }
  watch(() => JSON.stringify([context.unitId?.(), context.sheet().id, selectedIds.value]), () => rotationSides.clear(), { flush: 'sync' })
  watch([() => context.sheet(), () => context.revision(), () => context.generation?.(), () => context.unitId?.(), () => context.userId(), () => context.editing(), () => context.composing(), () => context.painter(),
    () => context.viewport().scrollLeft, () => context.viewport().scrollTop, () => context.viewport().zoom, () => context.viewport().width, () => context.viewport().height], () => {
    if (gesture.value && !isCurrent(gesture.value)) cancel()
    if (cropSession.value && !isCropCurrent(cropSession.value)) cancelCrop()
  })
  watch(() => context.selectedId(), id => { if (cropSession.value && id !== cropSession.value.original.id) cancelCrop() })
  watch(selectedIds, () => {
    if (gesture.value && !isCurrent(gesture.value)) cancel()
    if (cropSession.value && !isCropCurrent(cropSession.value)) cancelCrop()
  })
  onDeactivated(() => { active = false; cancel(); cancelCrop(); cache.clear() })
  onActivated(() => { active = true; cache.sync(resources.value, backgroundConfig.value); imageVersion.value++ })
  onUnmounted(() => { disposed = true; cancel(); cancelCrop(); cache.dispose() })
  return { imageError, imageVersion, galleryResource, gallerySource, galleryFailed, sceneOptions, menuPosition, selectedEditable, applyPopupTransform, begin, move, end, editAt, selectAt, hitIdAt, keydown, cancel,
    retryImages: () => { if (active && !disposed) { imageError.value = ''; cache.retry() } },
    hasControlAt: (position: { x: number; y: number }, pointerType?: string) => Boolean(pointerHit(position, pointerType)?.handle),
    cursorAt: (position: { x: number; y: number }, pointerType?: string) => {
      if (gesture.value) return gesture.value.cursor
      if (context.editing() || context.composing() || context.painter()) return undefined
      const hit = pointerHit(position, pointerType)
      if (!hit || !hit.handle && !cropSession.value && context.hitAllowed?.(hit.layout.image.id, position) === false) return undefined
      if (hit.handle) return hit.cursor
      const range = sheetImageGeometryRange(context.geometry(), hit.layout.image)
      return canEditWorksheetProtection(context.sheet(), context.userId()) && canEditProtectedRanges(context.sheet(), [range], context.userId())
        ? cropSession.value ? 'move' : 'grab' : 'default'
    },
    operateImageCrop, cropPreset: computed(() => SHEET_IMAGE_CROP_PRESETS.find(item => item.value === cropSession.value?.cropType)), isCropping: computed(() => Boolean(cropSession.value)),
    hasGesture: () => Boolean(gesture.value) }
}
