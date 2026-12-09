import { computed, shallowRef, watch, type Ref } from 'vue'
import { PDF_COMMANDS, type FPdf } from '../../api/pdf-facade.ts'
import type { OfficeStudio } from '../../api/office-studio.ts'
import type { PdfTextSpan } from '../../features/pdf/pdf-native-client.ts'
import type { PdfPage } from '../../features/pdf/pdf-page-plan.ts'
import { pdfSelectionRectangles, pdfSelectionText, pdfTextBounds, pdfTextPosition, stepPdfTextPosition,
  type PdfPagePoint, type PdfTextSelection } from './pdf-text-selection.ts'
import type { PdfRasterQueue } from './pdf-raster-queue.ts'

export function usePdfPageText(options: {
  pdf: () => FPdf
  studio: () => OfficeStudio
  page: () => PdfPage | undefined
  revision: Ref<number>
  permitted: () => boolean
  queue: PdfRasterQueue
  focus: () => void
  report: (reason: unknown) => void
}) {
  const layer = shallowRef<{
    pdf: FPdf; studio: OfficeStudio; userId: string; page: PdfPage; revision: number; spans: readonly PdfTextSpan[]
  }>()
  const selection = shallowRef<PdfTextSelection>()

  const allowed = () => {
    const pdf = options.pdf(), studio = options.studio()
    return !studio.isDisposed && options.permitted() && pdf.can('view') && pdf.can('copy')
      && !studio.getCommandDisabledReasons(PDF_COMMANDS.readText, pdf.getId()).length
  }
  function current(owner: NonNullable<typeof layer.value>): boolean {
    return owner.pdf === options.pdf() && owner.studio === options.studio() && owner.page === options.page()
      && owner.studio.currentUserId === owner.userId && options.revision.value === owner.revision && allowed()
      && owner.pdf.getRevision() === owner.revision
  }

  watch([options.pdf, options.studio, () => options.studio().currentUserId, options.page, options.revision, allowed],
    ([pdf, studio, userId, page, revision, permitted], _, cleanup) => {
      selection.value = undefined
      layer.value = undefined
      if (!page || !permitted) return
      const owner = { pdf, studio, userId, page, revision, spans: [] as readonly PdfTextSpan[] }
      const controller = new AbortController()
      const { signal } = controller
      cleanup(() => controller.abort())
      void options.queue.run(() => pdf.getPageText(page.id, { signal }), signal, true).then(spans => {
        if (!signal.aborted && current(owner)) layer.value = { ...owner, spans }
      }).catch(reason => {
        if (!signal.aborted && current(owner)) options.report(reason)
      })
    }, { immediate: true, flush: 'post' },
  )

  function start(point: PdfPagePoint, extend: boolean): boolean {
    const text = layer.value
    if (!text || !current(text)) return false
    const active = pdfTextPosition(text.spans, point, text.page.rotation, false)
    if (!active) { selection.value = undefined; return false }
    const anchor = extend ? selection.value?.anchor ?? active : active
    selection.value = { anchor, active }
    options.focus()
    return true
  }

  function move(point: PdfPagePoint): void {
    const text = layer.value, range = selection.value
    if (!text || !range || !current(text)) return
    const active = pdfTextPosition(text.spans, point, text.page.rotation, true)
    if (active && (active.span !== range.active.span || active.offset !== range.active.offset)) selection.value = { anchor: range.anchor, active }
  }

  function selectAll(): boolean {
    const text = layer.value
    if (!text?.spans.length || !current(text)) return false
    const last = text.spans.length - 1
    selection.value = { anchor: { span: 0, offset: pdfTextBounds(text.spans[0]!)[0] }, active: { span: last, offset: pdfTextBounds(text.spans[last]!)[1] } }
    return true
  }

  function step(direction: -1 | 1): boolean {
    const text = layer.value
    if (!text?.spans.length || !current(text)) return false
    const anchor = selection.value?.anchor ?? { span: 0, offset: pdfTextBounds(text.spans[0]!)[0] }
    const active = stepPdfTextPosition(text.spans, selection.value?.active ?? anchor, direction)
    selection.value = { anchor, active }
    return true
  }

  function selectedText(): string {
    const text = layer.value, range = selection.value
    return text && range && current(text) ? pdfSelectionText(text.spans, range) : ''
  }

  function copy(browser: Window | null | undefined, event?: ClipboardEvent): boolean {
    const text = layer.value
    const plain = selectedText()
    if (!text || !plain || !current(text)) return false
    if (event?.clipboardData) {
      event.clipboardData.setData('text/plain', plain)
      event.preventDefault()
      return true
    }
    const clipboard = browser?.navigator.clipboard
    if (!clipboard?.writeText) { options.report(new Error('浏览器未提供剪贴板访问。')); return false }
    void clipboard.writeText(plain).catch(reason => {
      if (current(text)) options.report(reason)
    })
    return true
  }

  return {
    ready: computed(() => !!layer.value?.spans.length && current(layer.value)),
    rectangles: computed(() => {
      const text = layer.value, range = selection.value
      return text && range && current(text) ? pdfSelectionRectangles(text.spans, range) : []
    }),
    start, move, selectAll, step, copy, selectedText,
    clear: () => { selection.value = undefined },
  }
}
