import { onScopeDispose, shallowRef, watch } from 'vue'
import type { FPdf, PdfContentObject, PdfContentObjectTransformPreview } from '../../api/pdf-facade.ts'
import type { PdfRenderedPage } from '../../features/pdf/pdf-native-client.ts'
import type { PdfPage } from '../../features/pdf/pdf-page-plan.ts'
import type { PdfRasterQueue } from './pdf-raster-queue.ts'
import type { PdfObjectPreview } from './use-pdf-object-pointer.ts'
import { createPdfTransformPreview } from './pdf-transform-preview.ts'

interface PreviewRequest {
  pdf: FPdf; page: PdfPage; owner: unknown; revision: number; dpi: number; includeAnnotations: boolean
  width: number; height: number; queue: PdfRasterQueue; transform: PdfContentObjectTransformPreview
  document: Document
}

export function usePdfObjectPreview(options: {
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
  selected: () => PdfContentObject | undefined
  preview: () => PdfObjectPreview | undefined
  queue: () => PdfRasterQueue
  ownerDocument: () => Document | undefined
}) {
  const frame = shallowRef<{ canvas: HTMLCanvasElement; version: number; transform: PdfContentObjectTransformPreview }>()
  const error = shallowRef('')
  let canvas: HTMLCanvasElement | undefined
  let version = 0
  const current = (request: PreviewRequest) => options.enabled() && options.ready() && options.preview()?.moving === true
    && request.pdf === options.pdf() && request.page === options.page() && request.owner === options.owner()
    && request.revision === options.revision() && request.dpi === options.dpi()
    && request.width === options.width() && request.height === options.height() && request.queue === options.queue()
    && request.document === options.ownerDocument()
    && request.includeAnnotations === options.includeAnnotations() && request.transform.objectId === options.selected()?.id
  const owns = (request: PreviewRequest) => current(request) && request.pdf.can('view') && request.pdf.can('edit') && current(request)
  const preview = createPdfTransformPreview<PreviewRequest, PdfRenderedPage>({
    render: (request, signal) => request.queue.run(() => {
      if (!owns(request)) throw new DOMException('PDF object preview is stale.', 'AbortError')
      return request.pdf.renderPage(request.page.id, { dpi: request.dpi, signal,
        includeAnnotations: request.includeAnnotations, contentObjectPreview: request.transform })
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
      frame.value = { canvas, version: ++version, transform: request.transform }
    },
    clear: () => { frame.value = undefined; if (canvas) canvas.width = canvas.height = 1; canvas = undefined },
    failed: reason => { error.value = reason instanceof Error ? reason.message : '无法预览 PDF 对象变换。' },
  })

  watch([options.pdf, options.page, options.owner, options.revision, options.dpi, options.width, options.height,
    options.includeAnnotations, options.queue, options.enabled, options.ready, options.ownerDocument, () => options.selected()?.id],
  () => { preview.cancel(); error.value = '' }, { flush: 'sync' })
  watch(options.preview, value => {
    const object = options.selected(), document = options.ownerDocument()
    if (!value?.moving || !object || !document || !options.enabled() || !options.ready()) { preview.cancel(); error.value = ''; return }
    preview.request({ pdf: options.pdf(), page: options.page(), owner: options.owner(), revision: options.revision(),
      dpi: options.dpi(), width: options.width(), height: options.height(), queue: options.queue(), document,
      includeAnnotations: options.includeAnnotations(), transform: { objectId: object.id, bounds: value.bounds, angle: value.angle } })
  }, { flush: 'post' })
  onScopeDispose(() => { preview.dispose(); canvas = undefined })
  function takeFrame() {
    const completed = frame.value
    frame.value = undefined
    canvas = undefined
    preview.cancel()
    error.value = ''
    return completed
  }
  return { frame, error, takeFrame }
}
