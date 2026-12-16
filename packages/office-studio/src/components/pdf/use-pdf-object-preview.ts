import { computed, onScopeDispose, shallowRef, watch } from 'vue'
import { translationTile, type DragTarget, type DragTile, type Transform } from './pdf-drag-tile.ts'
import { pdfInlinePlacement } from './pdf-inline-record.ts'
import { drawCanvasImage } from '../../rendering/canvas2d.ts'
import type { ImageCommand } from '../../rendering/contracts.ts'
import type { FPdf, PdfAnnotation, PdfAnnotationTransformPreview, PdfContentObject, PdfContentObjectTransformPreview, PdfRectangle } from '../../api/pdf-facade.ts'
import type { PdfRenderedPage } from '../../features/pdf/pdf-native-client.ts'
import type { PdfPage } from '../../features/pdf/pdf-page-plan.ts'
import type { PdfRasterQueue } from './pdf-raster-queue.ts'
import type { PdfObjectPreview } from './use-pdf-object-pointer.ts'
import { createPdfTransformPreview } from './pdf-transform-preview.ts'

interface PreviewRequest {
  pdf: FPdf; page: PdfPage; owner: unknown; revision: number; dpi: number; includeAnnotations: boolean
  width: number; height: number; queue: PdfRasterQueue; transform: Transform
  document: Document
}

interface PreviewContext {
  pdf: () => FPdf
  page: () => PdfPage
  owner: () => unknown
  revision: () => number
  dpi: () => number
  width: () => number
  height: () => number
  includeAnnotations: () => boolean
  enabled: () => boolean
  ready: () => boolean
  queue: () => PdfRasterQueue
  ownerDocument: () => Document | undefined
  translationSource?: () => HTMLCanvasElement | undefined
}

export function usePdfObjectPreview(options: PreviewContext & {
  selected: () => PdfContentObject | undefined
  preview: () => PdfObjectPreview | undefined
  pressedImage?: () => string | undefined
}) {
  return useNativePreview(options, () => options.selected()?.id, () => {
    const value = options.preview(), object = options.selected()
    if (object && value?.moving) return { objectId: object.id, bounds: value.bounds, angle: value.angle }
  }, options.selected, options.pressedImage)
}

export function usePdfAnnotationPreview(options: PreviewContext & {
  selected: () => PdfAnnotation | undefined
  preview: () => Pick<PdfAnnotationTransformPreview, 'bounds' | 'angle'> | undefined
}) {
  return useNativePreview(options, () => options.selected()?.id, () => {
    const value = options.preview(), item = options.selected()
    if (value && item && options.includeAnnotations() && !item.parentId && !item.locked && !item.readOnly && item.visible !== false) {
      return { annotationId: item.id, bounds: value.bounds, angle: value.angle }
    }
  }, options.selected)
}

export function usePdfLinkPreview(options: PreviewContext & {
  selected: () => string | undefined
  rectangle: () => PdfRectangle | undefined
  preview: () => { x: number; y: number } | undefined
}) {
  return useNativePreview(options, options.selected, () => {
    const value = options.preview(), linkId = options.selected()
    if (value && linkId && options.includeAnnotations()) return { linkId, x: value.x, y: value.y }
  }, options.rectangle)
}

function transformId(transform: Transform): string {
  if ('linkId' in transform) return transform.linkId
  return 'objectId' in transform ? transform.objectId : transform.annotationId
}

function imageTile(source: ImageBitmap, object: PdfContentObject, page: PdfPage, { width, height }: PdfRenderedPage) {
  const { crop: [x, y, right, bottom], opacity } = object.image!
  return {
    dispose: () => source.close(),
    project(transform: PdfContentObjectTransformPreview): ImageCommand {
      const box = pdfInlinePlacement({ ...object, ...transform }, [0, 0, 1, 1], width, height, page.rotation)
      return { kind: 'image', source, x: box.left, y: box.top, width: box.width, height: box.height, rotation: box.angle,
        flipX: object.flipX, flipY: object.flipY, opacity, sourceRect: { x, y, width: right - x, height: bottom - y } }
    },
  }
}

function useNativePreview(options: PreviewContext, selected: () => string | undefined, transform: () => Transform | undefined,
  target: () => DragTarget | undefined, pressedImage?: () => string | undefined) {
  const selectedObject = () => {
    const item = target()
    return item && 'basisRotation' in item ? item : undefined
  }
  type Frame = { canvas: HTMLCanvasElement; version: number; transform: Transform; tile?: DragTile; overlay?: ImageCommand }
  const backing = shallowRef<Frame>()
  const frame = computed<Frame | undefined>(() => {
    const value = backing.value
    if (!value?.tile) return value
    const latest = transform()
    if (!latest || transformId(latest) !== transformId(value.transform)) return
    return { ...value, transform: latest, overlay: value.tile.project(latest) }
  })
  let projecting = false
  let fallback = false
  const error = shallowRef('')
  let canvas: HTMLCanvasElement | undefined
  let version = 0
  const current = (request: PreviewRequest) => options.enabled() && options.ready() && (!!transform() || !!selectedObject()?.image && projecting)
    && request.pdf === options.pdf() && request.page === options.page() && request.owner === options.owner()
    && request.revision === options.revision() && request.dpi === options.dpi()
    && request.width === options.width() && request.height === options.height() && request.queue === options.queue()
    && request.document === options.ownerDocument()
    && request.includeAnnotations === options.includeAnnotations() && transformId(request.transform) === selected()
  const owns = (request: PreviewRequest) => current(request) && request.pdf.can('view') && request.pdf.can('annotationId' in request.transform ? 'annotate' : 'edit') && current(request)
  const preview = createPdfTransformPreview<PreviewRequest, (PdfRenderedPage & { tile?: DragTile }) | undefined>({
    minimumInterval: 0,
    render: (request, signal) => request.queue.run(async () => {
      if (!owns(request)) throw new DOMException('PDF object preview is stale.', 'AbortError')
      const object = selectedObject()
      const render = (dragBackdrop = false) => request.pdf.renderPage(request.page.id, { dpi: request.dpi, signal,
        includeAnnotations: request.includeAnnotations, ...(dragBackdrop && { dragBackdrop }),
        ...('annotationId' in request.transform ? { annotationPreview: request.transform }
          : 'linkId' in request.transform ? { linkPreview: request.transform } : { contentObjectPreview: request.transform }) })
      if (!fallback && object?.image) {
        try {
          if (request.pdf.can('copy')) {
            const source = await request.pdf.getImagePreviewSource(request.page.id, object.id, { signal })
            if (source && owns(request)) {
              // Decode while the Worker paints the background. Both results have
              // to settle so a failed native render cannot leak a late bitmap.
              const [page, decoded] = await Promise.allSettled([
                render(true),
                createImageBitmap(source),
              ])
              if (decoded.status === 'fulfilled') {
                if (page.status === 'fulfilled' && !signal.aborted && owns(request) && request.pdf.can('copy')) {
                  return { ...page.value, tile: imageTile(decoded.value, object, request.page, page.value) }
                }
                decoded.value.close()
              }
              signal.throwIfAborted()
            }
          }
        } catch (reason) {
          if (signal.aborted || !owns(request)) throw reason
        }
        // File and command permissions can allow movement without access to source pixels.
        projecting = false
        fallback = true
        const latest = transform()
        if (!latest) return
        request.transform = latest
      }
      const item = target(), source = options.translationSource?.()
      if (!fallback && source && item && !object?.image) {
        try {
          const raster = await render(true)
          if (!owns(request)) throw new DOMException('PDF drag preview is stale.', 'AbortError')
          const tile = source === options.translationSource?.() && translationTile(request.document, request.page, item, source, raster)
          if (tile) return { ...raster, tile }
        } catch (reason) {
          if (signal.aborted || !owns(request)) throw reason
        }
        projecting = false
        fallback = true
        const latest = transform()
        if (latest) request.transform = latest
      }
      return render()
    }, signal, false),
    discard: raster => raster?.tile?.dispose(),
    apply: (request, raster) => {
      if (!raster) return
      try {
        if (!owns(request) || raster.tile && selectedObject()?.image && !request.pdf.can('copy')) {
          projecting = false
          return
        }
        const { width, height, pixels } = raster
        if (!Number.isSafeInteger(width) || !Number.isSafeInteger(height) || width <= 0 || height <= 0 || pixels.byteLength !== width * height * 4) throw new Error('PDF 页面像素尺寸无效。')
        canvas ??= request.document.createElement('canvas')
        const context = canvas.getContext('2d')
        if (!context) throw new Error('无法绘制 PDF 对象预览。')
        const image = new ImageData(new Uint8ClampedArray(pixels.buffer, pixels.byteOffset, pixels.byteLength), width, height)
        canvas.width = width; canvas.height = height
        context.putImageData(image, 0, 0)
        backing.value = { canvas, version: ++version, transform: request.transform, tile: raster.tile }
      } finally {
        if (raster.tile && backing.value?.tile !== raster.tile) raster.tile.dispose()
      }
    },
    clear: () => {
      projecting = false
      fallback = false
      backing.value?.tile?.dispose()
      backing.value = undefined
      if (canvas) canvas.width = canvas.height = 1
      canvas = undefined
    },
    failed: reason => { error.value = reason instanceof Error ? reason.message : '无法预览 PDF 对象变换。' },
  })

  watch([options.pdf, options.page, options.owner, options.revision, options.dpi, options.width, options.height,
    options.includeAnnotations, options.queue, options.enabled, options.ready, options.ownerDocument, selected],
  () => { preview.cancel(); error.value = '' }, { flush: 'sync' })
  watch([transform, () => pressedImage?.(), selected], ([value, pressed], [previous]) => {
    const document = options.ownerDocument()
    const object = selectedObject()
    // Prepare on pointer-down, including a click immediately followed by a drag.
    // Only show the detached image when the gesture crosses the move threshold.
    if (!value && !previous && projecting && object?.image) return
    if (!value && pressed && pressed === object?.id && object.image && !fallback) {
      value = { objectId: object.id, bounds: object.bounds, angle: object.angle }
    }
    if (!value || !document || !options.enabled() || !options.ready()) { preview.cancel(); error.value = ''; return }
    if (projecting) return
    projecting = !fallback && (!!object?.image || !!options.translationSource?.())
    preview.request({ pdf: options.pdf(), page: options.page(), owner: options.owner(), revision: options.revision(),
      dpi: options.dpi(), width: options.width(), height: options.height(), queue: options.queue(), document,
      includeAnnotations: options.includeAnnotations(), transform: value })
  }, { flush: 'post' })
  onScopeDispose(() => { preview.dispose(); canvas = undefined })
  function takeFrame(final?: Transform) {
    const completed = backing.value
    if (completed?.tile && final && transformId(completed.transform) === transformId(final)) {
      // Merge once for the gap between pointer-up and the committed native paint.
      const context = completed.canvas.getContext('2d')
      const image = completed.tile.project(final)
      if (!context) { preview.cancel(); return }
      context.save()
      try { drawCanvasImage(context, image) }
      catch { preview.cancel(); return }
      finally { context.restore() }
      completed.tile.dispose()
      completed.tile = undefined
      completed.version = ++version
      completed.transform = final
    }
    if (completed?.tile || completed && final && transformId(completed.transform) !== transformId(final)) { preview.cancel(); return }
    backing.value = undefined
    canvas = undefined
    preview.cancel()
    error.value = ''
    return completed
  }
  return { frame, error, takeFrame }
}
