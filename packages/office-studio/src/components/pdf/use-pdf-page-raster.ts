import { computed, onScopeDispose, ref, shallowRef, watch } from 'vue'
import type { FPdf } from '../../api/pdf-facade.ts'
import type { PdfPage } from '../../features/pdf/pdf-page-plan.ts'
import type { PdfRasterQueue } from './pdf-raster-queue.ts'
import type { PdfStructuredContent } from '../../features/pdf/pdf-structured-content.ts'
import type { PdfAnnotationBounds } from '../../features/pdf/pdf-annotation-model.ts'
import { pdfContentBodyBackdrop } from '../../features/pdf/pdf-content-text-preview.ts'

export interface PdfPageRasterFrame { readonly canvas: HTMLCanvasElement; readonly version: number; readonly editingTextBoxId?: string; readonly editingContentObjectId?: string }
interface FrameOwner {
  pdf: FPdf; page: PdfPage; owner: unknown; revision: number; dpi: number; thumbnail: boolean; includeAnnotations: boolean
  editingTextBoxId?: string; editingContentObjectId?: string; editingContentObjectBody?: PdfStructuredContent; editingBodyKey?: string; editingContentObjectBounds?: PdfAnnotationBounds; editingBoundsKey?: string; queue: PdfRasterQueue; document: Document
}

/** A page edit keeps the last visible frame until its replacement is complete. */
export function usePdfPageRaster(options: {
  pdf: () => FPdf; page: () => PdfPage; owner: () => unknown; revision: () => number; dpi: () => number
  includeAnnotations: () => boolean; queue: () => PdfRasterQueue; background: () => boolean; thumbnail?: () => boolean; preload?: () => boolean
  editingTextBoxId?: () => string | undefined; editingContentObjectId?: () => string | undefined; editingContentObjectBody?: () => PdfStructuredContent | undefined
  editingContentObjectBounds?: () => PdfAnnotationBounds | undefined
  enabled: () => boolean; ownerDocument: () => Document | undefined
}) {
  const thumbnail = () => options.thumbnail?.() ?? false
  const frame = shallowRef<PdfPageRasterFrame>()
  const loading = ref(false), error = ref('')
  const dpiRequest = ref(0)
  const editingBodyKey = computed(() => {
    const body = options.editingContentObjectBody?.()
    return body === undefined ? undefined : JSON.stringify(pdfContentBodyBackdrop(body))
  })
  const editingBoundsKey = computed(() => {
    const bounds = options.editingContentObjectBounds?.()
    return bounds === undefined ? undefined : JSON.stringify(bounds)
  })
  let canvas: HTMLCanvasElement | undefined, displayed: FrameOwner | undefined, rendered: FrameOwner | undefined
  let pending: AbortController | undefined, version = 0, disposed = false

  function clear(): void {
    frame.value = undefined
    if (canvas) canvas.width = canvas.height = 1
    canvas = undefined
    displayed = rendered = undefined
  }

  function capture(): FrameOwner | undefined {
    const document = options.ownerDocument()
    if (!document || !options.enabled()) return
    return { pdf: options.pdf(), page: options.page(), owner: options.owner(), revision: options.revision(),
      dpi: options.dpi(), thumbnail: thumbnail(), editingTextBoxId: options.editingTextBoxId?.(), editingContentObjectId: options.editingContentObjectId?.(),
      editingContentObjectBody: options.editingContentObjectBody?.(),
      editingBodyKey: editingBodyKey.value,
      editingContentObjectBounds: options.editingContentObjectBounds?.(),
      editingBoundsKey: editingBoundsKey.value,
      includeAnnotations: options.includeAnnotations(), queue: options.queue(), document }
  }

  function matches(context: FrameOwner): boolean {
    return !disposed && options.enabled() && context.pdf === options.pdf() && context.owner === options.owner()
      && context.editingTextBoxId === options.editingTextBoxId?.() && context.page === options.page() && context.revision === options.revision()
      && context.editingContentObjectId === options.editingContentObjectId?.()
      && context.editingBodyKey === editingBodyKey.value
      && context.editingBoundsKey === editingBoundsKey.value
      && context.thumbnail === thumbnail() && context.includeAnnotations === options.includeAnnotations() && context.queue === options.queue()
      && context.document === options.ownerDocument()
  }

  function owns(context: FrameOwner): boolean {
    if (!matches(context) || !context.pdf.can('view') || !matches(context)) return false
    try { return context.pdf.getRevision() === context.revision && matches(context) }
    catch { return false }
  }

  function compatible(context: FrameOwner): boolean {
    const before = displayed
    return !!before && before.pdf === context.pdf && before.owner === context.owner && before.document === context.document
      && before.thumbnail === context.thumbnail && before.includeAnnotations === context.includeAnnotations && before.page.id === context.page.id
      && before.page.sourceIndex === context.page.sourceIndex && before.page.blankFrameSourceIndex === context.page.blankFrameSourceIndex
      && before.page.width === context.page.width && before.page.height === context.page.height && before.page.rotation === context.page.rotation
  }

  // Identity and permission-owner changes remove pixels synchronously, including
  // during a queued/late native completion. Content changes keep the same page.
  watch([options.pdf, options.owner, options.enabled, options.ownerDocument, thumbnail], () => {
    pending?.abort()
    clear()
    loading.value = false
    error.value = ''
  }, { flush: 'sync' })

  // The Canvas scales an existing frame immediately. Finish one raster at a
  // time and then request the latest DPI, instead of terminating its Worker
  // on every wheel step. Content and ownership changes still cancel it.
  watch(options.dpi, () => { if (!pending) dpiRequest.value++ }, { flush: 'sync' })

  watch([options.pdf, options.page, options.owner, options.revision, dpiRequest,
    thumbnail, options.includeAnnotations, options.queue, options.enabled, options.ownerDocument, () => options.editingTextBoxId?.(), () => options.editingContentObjectId?.(),
    () => editingBodyKey.value, () => editingBoundsKey.value], (_value, _previous, cleanup) => {
    const context = capture()
    if (!context || !owns(context)) { clear(); loading.value = false; error.value = ''; return }
    if (!compatible(context)) clear()
    // Unaffected immutable pages can reuse their frame across another page's edit.
    if (frame.value && rendered?.page === context.page && rendered.dpi === context.dpi && rendered.editingTextBoxId === context.editingTextBoxId
      && rendered.editingContentObjectId === context.editingContentObjectId && rendered.editingBodyKey === context.editingBodyKey
      && rendered.editingBoundsKey === context.editingBoundsKey) { loading.value = false; return }
    const controller = new AbortController()
    const { signal } = controller
    pending = controller
    cleanup(() => { controller.abort(); if (pending === controller) pending = undefined })
    loading.value = true
    error.value = ''
    void context.queue.run(() => {
      if (signal.aborted || !owns(context)) throw new DOMException('PDF page render is stale.', 'AbortError')
      return context.pdf.renderPage(context.page.id, { dpi: context.dpi, signal, thumbnail: context.thumbnail, includeAnnotations: context.includeAnnotations,
        editingTextBoxId: context.editingTextBoxId, editingContentObjectId: context.editingContentObjectId, editingContentObjectBody: context.editingContentObjectBody,
        editingContentObjectBounds: context.editingContentObjectBounds })
    }, signal, options.background(), options.preload).then(raster => {
      if (signal.aborted || !owns(context)) return
      const { width, height, pixels } = raster
      if (!Number.isSafeInteger(width) || !Number.isSafeInteger(height) || width <= 0 || height <= 0 || pixels.byteLength !== width * height * 4) {
        throw new Error('PDF 页面像素尺寸无效。')
      }
      canvas ??= context.document.createElement('canvas')
      const target = canvas.getContext('2d')
      if (!target) throw new Error('无法写入 PDF 页面画布。')
      const image = new ImageData(new Uint8ClampedArray(pixels.buffer, pixels.byteOffset, pixels.byteLength), width, height)
      canvas.width = width; canvas.height = height
      target.putImageData(image, 0, 0)
      displayed = rendered = context
      frame.value = { canvas, version: ++version, editingTextBoxId: context.editingTextBoxId, editingContentObjectId: context.editingContentObjectId }
    }).catch(reason => {
      if (!signal.aborted && owns(context)) error.value = reason instanceof Error ? reason.message : '无法显示 PDF 页面。'
    }).finally(() => {
      if (pending !== controller) return
      pending = undefined
      loading.value = false
      if (!disposed && options.dpi() !== context.dpi) dpiRequest.value++
    })
  }, { immediate: true, flush: 'post' })

  /** Transfer the completed drag frame; no second full-page Canvas copy is needed. */
  function retain(value: PdfPageRasterFrame, committedRevision: number): boolean {
    const context = capture()
    if (!context || disposed || !frame.value || !displayed || context.pdf !== displayed.pdf || context.owner !== displayed.owner
      || context.document !== displayed.document || !compatible(context) || !context.pdf.can('view') || !matches(context)) return false
    try { if (context.pdf.getRevision() !== committedRevision || !matches(context)) return false }
    catch { return false }
    if (canvas && canvas !== value.canvas) canvas.width = canvas.height = 1
    canvas = value.canvas
    displayed = context
    rendered = undefined
    frame.value = { canvas, version: ++version }
    return true
  }

  onScopeDispose(() => { disposed = true; pending?.abort(); pending = undefined; clear(); loading.value = false })
  function currentCanvas() {
    if (rendered && !rendered.editingContentObjectId && !rendered.editingTextBoxId
      && rendered.dpi === options.dpi() && matches(rendered)) return canvas
  }
  return { frame, loading, error, retain, currentCanvas }
}
