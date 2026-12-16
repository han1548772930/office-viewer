import { computed, onScopeDispose, shallowRef, watch } from 'vue'
import { pdfTextBoxContent } from '../../features/pdf/pdf-text-box-content.ts'
import { canProjectNativeText, nativeTextTile } from './pdf-native-text-drag.ts'
import type { ImageCommand } from '../../rendering/contracts.ts'
import type { FPdf, PdfLinkTransformPreview, PdfAnnotation, PdfAnnotationTransformPreview, PdfContentObject, PdfContentObjectTransformPreview } from '../../api/pdf-facade.ts'
import type { PdfRenderedPage } from '../../features/pdf/pdf-native-client.ts'
import type { PdfPage } from '../../features/pdf/pdf-page-plan.ts'
import type { PdfRasterQueue } from './pdf-raster-queue.ts'
import type { PdfObjectPreview } from './use-pdf-object-pointer.ts'
import { createPdfTransformPreview } from './pdf-transform-preview.ts'

type Transform = PdfContentObjectTransformPreview | PdfAnnotationTransformPreview | PdfLinkTransformPreview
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
}

export function usePdfObjectPreview(options: PreviewContext & {
  selected: () => PdfContentObject | undefined
  preview: () => PdfObjectPreview | undefined
}) {
  return useNativePreview(options, () => options.selected()?.id, () => {
    const value = options.preview(), object = options.selected()
    if (object && value?.moving) return { objectId: object.id, bounds: value.bounds, angle: value.angle }
  }, options.selected)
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
  })
}

export function usePdfLinkPreview(options: PreviewContext & {
  selected: () => string | undefined
  preview: () => { x: number; y: number } | undefined
}) {
  return useNativePreview(options, options.selected, () => {
    const value = options.preview(), linkId = options.selected()
    if (value && linkId && options.includeAnnotations()) return { linkId, x: value.x, y: value.y }
  })
}

function transformId(transform: Transform): string {
  if ('linkId' in transform) return transform.linkId
  return 'objectId' in transform ? transform.objectId : transform.annotationId
}

function useNativePreview(options: PreviewContext, selected: () => string | undefined, transform: () => Transform | undefined,
  selectedObject?: () => PdfContentObject | undefined) {
  type Tile = ReturnType<typeof nativeTextTile>
  type Frame = { canvas: HTMLCanvasElement; version: number; transform: Transform; tile?: Tile; overlay?: ImageCommand }
  const backing = shallowRef<Frame>()
  const frame = computed<Frame | undefined>(() => {
    const value = backing.value
    if (!value?.tile) return value
    const latest = transform()
    if (!latest || !('objectId' in latest)) return
    return { ...value, transform: latest, overlay: value.tile.project(latest) }
  })
  let projecting = false
  let fallback = false
  const error = shallowRef('')
  let canvas: HTMLCanvasElement | undefined
  let version = 0
  const current = (request: PreviewRequest) => options.enabled() && options.ready() && !!transform()
    && request.pdf === options.pdf() && request.page === options.page() && request.owner === options.owner()
    && request.revision === options.revision() && request.dpi === options.dpi()
    && request.width === options.width() && request.height === options.height() && request.queue === options.queue()
    && request.document === options.ownerDocument()
    && request.includeAnnotations === options.includeAnnotations() && transformId(request.transform) === selected()
  const owns = (request: PreviewRequest) => current(request) && request.pdf.can('view') && request.pdf.can('annotationId' in request.transform ? 'annotate' : 'edit') && current(request)
  const preview = createPdfTransformPreview<PreviewRequest, PdfRenderedPage & { tile?: Tile }>({
    minimumInterval: selectedObject ? 0 : undefined,
    render: (request, signal) => request.queue.run(async () => {
      if (!owns(request)) throw new DOMException('PDF object preview is stale.', 'AbortError')
      const object = selectedObject?.()
      if (!fallback && object && canProjectNativeText(object)) {
        try {
          const records = await request.pdf.getContentLayout(request.page.id, object.id, { body: pdfTextBoxContent(object.text), signal })
          if (!owns(request)) throw new DOMException('PDF text preview is stale.', 'AbortError')
          const raster = await request.pdf.renderPage(request.page.id, { dpi: request.dpi, signal,
            includeAnnotations: request.includeAnnotations, editingContentObjectId: object.id })
          if (!owns(request)) throw new DOMException('PDF text preview is stale.', 'AbortError')
          const tile = nativeTextTile(request.document, request.page, object, records, raster.width, raster.height)
          if (tile) return { ...raster, tile }
        } catch (reason) {
          if (signal.aborted || !owns(request)) throw reason
        }
        // An incomplete layout falls back to the authoritative page renderer.
        projecting = false
        fallback = true
        const latest = transform()
        if (latest) request.transform = latest
      }
      return request.pdf.renderPage(request.page.id, { dpi: request.dpi, signal,
        includeAnnotations: request.includeAnnotations,
        ...('annotationId' in request.transform ? { annotationPreview: request.transform }
          : 'linkId' in request.transform ? { linkPreview: request.transform } : { contentObjectPreview: request.transform }) })
    }, signal, false),
    apply: (request, raster) => {
      if (!owns(request)) return
      const { width, height, pixels } = raster
      if (!Number.isSafeInteger(width) || !Number.isSafeInteger(height) || width <= 0 || height <= 0 || pixels.byteLength !== width * height * 4) throw new Error('PDF 页面像素尺寸无效。')
      canvas ??= request.document.createElement('canvas')
      const context = canvas.getContext('2d')
      if (!context) throw new Error('无法绘制 PDF 对象预览。')
      const image = new ImageData(new Uint8ClampedArray(pixels.buffer, pixels.byteOffset, pixels.byteLength), width, height)
      canvas.width = width; canvas.height = height
      context.putImageData(image, 0, 0)
      backing.value = { canvas, version: ++version, transform: request.transform, tile: raster.tile }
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
  watch(transform, value => {
    const document = options.ownerDocument()
    if (!value || !document || !options.enabled() || !options.ready()) { preview.cancel(); error.value = ''; return }
    if (projecting) return
    const object = selectedObject?.()
    projecting = !fallback && !!object && canProjectNativeText(object)
    preview.request({ pdf: options.pdf(), page: options.page(), owner: options.owner(), revision: options.revision(),
      dpi: options.dpi(), width: options.width(), height: options.height(), queue: options.queue(), document,
      includeAnnotations: options.includeAnnotations(), transform: value })
  }, { flush: 'post' })
  onScopeDispose(() => { preview.dispose(); canvas = undefined })
  function takeFrame(final?: PdfContentObjectTransformPreview) {
    const completed = backing.value
    if (completed?.tile && final && transformId(completed.transform) === final.objectId) {
      // Merge once for the gap between pointer-up and the committed native paint.
      const context = completed.canvas.getContext('2d')
      const image = completed.tile.project(final)
      if (!context || !image.sourceRect) { preview.cancel(); return }
      context.save()
      try {
        context.translate(image.x + image.width / 2, image.y + image.height / 2)
        context.rotate((image.rotation ?? 0) * Math.PI / 180)
        context.beginPath()
        context.rect(-image.width / 2, -image.height / 2, image.width, image.height)
        context.clip()
        context.drawImage(image.source, -image.width / 2, -image.height / 2,
          image.width / image.sourceRect.width, image.height / image.sourceRect.height)
      } catch { preview.cancel(); return }
      finally { context.restore() }
      completed.tile.dispose()
      completed.tile = undefined
      completed.version = ++version
      completed.transform = final
    }
    if (completed?.tile) { preview.cancel(); return }
    backing.value = undefined
    canvas = undefined
    preview.cancel()
    error.value = ''
    return completed
  }
  return { frame, error, takeFrame }
}
