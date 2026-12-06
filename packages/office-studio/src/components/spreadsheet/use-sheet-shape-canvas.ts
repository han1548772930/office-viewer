import { computed, onActivated, onDeactivated, onUnmounted, ref, watch } from 'vue'
import type { SheetDrawingAffineGeometry, SheetDrawingRef, SheetDrawingShapeDTO } from '../../domain/sheet-drawings.ts'
import type { SheetImageResource } from '../../domain/sheet-images.ts'
import type { DrawCommand } from '../../rendering/contracts.ts'
import type { SheetDrawingScene } from '../../features/drawing-groups/index.ts'
import { renderSheetShapeRaster, renderSheetShapeRasterAsync, type SheetShapeRaster } from '../../features/sheet-shapes/sheet-shape-renderer.ts'
import { sheetShapeCanvasPath } from '../../features/sheet-shapes/sheet-shape-geometry.ts'
import { drawingAffinePoint, invertDrawingAffine } from '../../domain/drawing-affine.ts'
import { decodeSheetImageSource, prepareSheetImageResources } from '../../features/sheet-images/sheet-image-io.ts'
import { sheetShapePictureResources } from '../../features/sheet-shapes/sheet-shape-media.ts'
import { sheetShapePathStroke, type ShapeRenderInput } from '../../domain/sheet-shapes.ts'
import { readOfficeOleOccurrence, type OfficeOleFile } from '../../domain/office-ole-attachment'
import { officeOleCanvasCommands } from '../../features/attachments/office-ole-canvas'

interface ShapeCanvasContext {
  computeFactory?(): import('../../features/sheet-shapes/sheet-shape-renderer').SheetShapeRasterOptions['computeClientFactory']
  shapes(): readonly SheetDrawingShapeDTO[]
  scene(): SheetDrawingScene | undefined
  preview(): ReadonlyMap<string, SheetDrawingAffineGeometry>
  contentPreview?(id: string): ShapeRenderInput | undefined
  visible(ref: { kind: 'shape'; id: string }, frame: SheetDrawingAffineGeometry): boolean
  render(): void
  oleFiles?(): Readonly<Record<string, OfficeOleFile>>
}
interface Entry { key: string; raster: SheetShapeRaster }
const resourceKey = (resource: SheetImageResource) => `${resource.id}\0${resource.source}`
/** Cache only visible shape bitmaps; the spreadsheet renderer performs the
 * shared frozen-pane clipping and WebGPU/Canvas2D image composition. */
export function useSheetShapeCanvas(context: ShapeCanvasContext) {
  const cache = new Map<string, Entry>(), media = new Map<string, HTMLImageElement>(), mediaVersion = ref(0), activation = ref(0), errors = ref<string[]>([])
  const pending = new Map<string, { key: string; controller: AbortController; promise: Promise<void> }>(), rasterVersion = ref(0)
  const rasterErrors = new Map<string, { key: string; message: string }>()
  let rasterQueue = Promise.resolve()
  let active = true, disposed = false, controller: AbortController | undefined, epoch = 0
  let hitContext: CanvasRenderingContext2D | null | undefined
  const geometryFor = (shape: SheetDrawingShapeDTO) => context.preview().get(`shape:${shape.id}`) ?? context.scene()?.objects.find(object => object.ref.kind === 'shape' && object.ref.id === shape.id)?.geometry ?? shape.geometry
  const projected = computed(() => context.shapes().map(shape => { const preview = context.contentPreview?.(shape.id); return { ...shape, ...preview, geometry: preview?.geometry ?? geometryFor(shape) } }))
  const commands = computed<DrawCommand[]>(() => {
    mediaVersion.value
    rasterVersion.value
    const result: DrawCommand[] = [], keep = new Set<string>(), failures: string[] = []; let bytes = 0
    const shapes = projected.value, relationVersion = shapes.filter(shape => !shape.shapeData?.connector).map(shape => ({ id: shape.id, source: shape.source, geometry: shape.geometry }))
    for (const shape of shapes) {
      if (shape.visible === false || !context.visible({ kind: 'shape', id: shape.id }, shape.geometry)) continue
      const ole = readOfficeOleOccurrence(shape.metadata)
      if (ole) {
        const prior = cache.get(shape.id); prior?.raster.dispose(); cache.delete(shape.id)
        result.push(...officeOleCanvasCommands(ole, shape.geometry.width, shape.geometry.height,
          ole.attachmentId ? context.oleFiles?.()[ole.attachmentId] : undefined).map(command => ({ ...command,
            matrix: shape.geometry.matrix, drawingRef: { kind: 'shape' as const, id: shape.id } })))
        continue
      }
      keep.add(shape.id)
      const key = JSON.stringify([shape, shape.shapeData?.connector ? relationVersion : undefined, mediaVersion.value]), prior = cache.get(shape.id)
      try {
        if (prior?.key === key) { bytes += prior.raster.bytes; result.push(prior.raster.command); continue }
        prior?.raster.dispose(); cache.delete(shape.id)
        const waiting = pending.get(shape.id)
        if (waiting?.key === key) continue
        waiting?.controller.abort(); pending.delete(shape.id)
        const failure = rasterErrors.get(shape.id)
        if (failure?.key === key) { failures.push(failure.message); continue }
        const raster = renderSheetShapeRaster(shape, { maxWorkingBytes: 64 * 1024 * 1024 - bytes, imageSource: resource => media.get(resourceKey(resource)), connectors: { shapes }, sourceVersion: ++epoch })
        bytes += raster.bytes; cache.set(shape.id, { key, raster }); result.push(raster.command)
      } catch (error) {
        if (!(error instanceof Error) || !error.message.startsWith('DRAWINGML_ASYNC_REQUIRED')) { failures.push(error instanceof Error ? error.message : '形状绘制失败。'); continue }
        const controller = new AbortController(), request = { key, controller, promise: Promise.resolve() }, sourceVersion = ++epoch
        request.promise = rasterQueue.then(async () => {
          if (!active || disposed || controller.signal.aborted) return
          const raster = await renderSheetShapeRasterAsync(shape, { computeClientFactory: context.computeFactory?.(), maxWorkingBytes: 64 * 1024 * 1024 - [...cache.values()].reduce((sum, entry) => sum + entry.raster.bytes, 0),
            imageSource: resource => media.get(resourceKey(resource)), connectors: { shapes }, sourceVersion, signal: controller.signal })
          const current = projected.value.find(item => item.id === shape.id), currentRelations = projected.value.filter(shape => !shape.shapeData?.connector).map(shape => ({ id: shape.id, source: shape.source, geometry: shape.geometry }))
          if (!active || disposed || controller.signal.aborted || pending.get(shape.id) !== request
            || JSON.stringify([current, current?.shapeData?.connector ? currentRelations : undefined, mediaVersion.value]) !== key) { raster.dispose(); return }
          cache.set(shape.id, { key, raster }); rasterErrors.delete(shape.id); rasterVersion.value++; context.render()
        }).catch(reason => { if (active && !disposed && !controller.signal.aborted) { rasterErrors.set(shape.id, { key, message: reason instanceof Error ? reason.message : '形状效果准备失败。' }); rasterVersion.value++; context.render() } })
          .finally(() => { if (pending.get(shape.id) === request) pending.delete(shape.id) })
        pending.set(shape.id, request); rasterQueue = request.promise
      }
    }
    for (const [id, entry] of cache) if (!keep.has(id)) { entry.raster.dispose(); cache.delete(id) }
    for (const [id, request] of pending) if (!keep.has(id)) { request.controller.abort(); pending.delete(id) }
    errors.value = failures
    return result
  })
  const mediaRequest = computed(() => { activation.value; return sheetShapePictureResources(context.shapes().filter(shape => !readOfficeOleOccurrence(shape.metadata))) })
  watch(mediaRequest, async resources => {
    // Immediate Vue watchers run before the caller finishes constructing its
    // Canvas lifecycle. Resume only after the owner has initialized that state.
    await Promise.resolve()
    controller?.abort(); const task = new AbortController(); controller = task
    const keys = new Set(resources.map(resourceKey))
    for (const [key, image] of media) if (!keys.has(key)) { image.src = ''; media.delete(key) }
    if (!active || disposed) return
    let bytes = [...media.values()].reduce((sum, image) => sum + image.naturalWidth * image.naturalHeight * 4, 0)
    try {
      for (const resource of resources) {
        const key = resourceKey(resource); if (media.has(key)) continue
        if (bytes + resource.width * resource.height * 4 > 32 * 1024 * 1024) throw new Error('形状填充图片超过32MiB解码预算。')
        const prepared = (await prepareSheetImageResources([resource], { signal: task.signal }))[0]!, image = await decodeSheetImageSource(prepared.source, task.signal)
        if (task.signal.aborted || disposed || controller !== task) { image.src = ''; return }
        bytes += image.naturalWidth * image.naturalHeight * 4
        if (bytes > 32 * 1024 * 1024) { image.src = ''; throw new Error('形状填充图片超过32MiB解码预算。') }
        media.set(key, image); mediaVersion.value++
      }
      context.render()
    } catch (error) { if (!task.signal.aborted) errors.value = [error instanceof Error ? error.message : '形状填充图片准备失败。'] }
  }, { immediate: true })
  function hit(ref: SheetDrawingRef, world: { x: number; y: number }): boolean {
    if (ref.kind !== 'shape') return true
    const shape = projected.value.find(shape => shape.id === ref.id)
    if (!shape || shape.visible === false || shape.selectable === false) return false
    const raster = cache.get(ref.id)?.raster
    const point = drawingAffinePoint(invertDrawingAffine(shape.geometry.matrix), world.x, world.y)
    if (readOfficeOleOccurrence(shape.metadata) || shape.shapeData?.smartArt) return point.x >= 0 && point.y >= 0 && point.x <= shape.geometry.width && point.y <= shape.geometry.height
    if (!raster?.geometry) return false
    const target = hitContext ??= document.createElement('canvas').getContext('2d')
    if (!target) return false
    const data = shape.shapeData
    for (const [index, path] of raster.geometry.paths.entries()) {
      const outline = raster.hitPaths?.[index] ?? sheetShapeCanvasPath(path.commands)
      if (path.fill !== 'none' && data?.fill?.kind !== 'none' && target.isPointInPath(outline, point.x, point.y, path.fill === 'evenodd' ? 'evenodd' : 'nonzero')) return true
      const stroke = sheetShapePathStroke(data, index)
      target.lineWidth = Math.max(8, stroke?.width ?? 1)
      target.lineCap = stroke?.cap === 'round' || stroke?.cap === 'square' ? stroke.cap : 'butt'
      if (path.stroke && target.isPointInStroke(outline, point.x, point.y)) return true
    }
    const rect = raster.geometry.textRect
    return !!data?.text?.text && point.x >= rect.left && point.x <= rect.left + rect.width && point.y >= rect.top && point.y <= rect.top + rect.height
  }
  function clear() { for (const request of pending.values()) request.controller.abort(); pending.clear(); rasterErrors.clear(); for (const entry of cache.values()) entry.raster.dispose(); cache.clear(); for (const image of media.values()) image.src = ''; media.clear(); if (hitContext) hitContext.canvas.width = hitContext.canvas.height = 1; hitContext = undefined }
  onActivated(() => { active = true; activation.value++; mediaVersion.value++; context.render() })
  watch(() => context.computeFactory?.(), () => { controller?.abort(); clear(); activation.value++; mediaVersion.value++; context.render() }, { flush: 'sync' })
  onDeactivated(() => { active = false; controller?.abort(); clear() })
  onUnmounted(() => { disposed = true; active = false; controller?.abort(); clear() })
  function borrowRaster(shape: ShapeRenderInput): SheetShapeRaster | undefined {
    void commands.value
    const current = projected.value.find(item => item.id === shape.id)
    if (!active || disposed || !current || JSON.stringify(current) !== JSON.stringify(shape)) return undefined
    return cache.get(shape.id)?.raster
  }
  return { commands, errors, hit, borrowRaster, imageSource: (resource: SheetImageResource) => media.get(resourceKey(resource)) }
}
