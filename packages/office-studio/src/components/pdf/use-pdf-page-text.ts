import { computed, onScopeDispose, shallowRef, watch, type Ref } from 'vue'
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
  visiblePages?: () => readonly PdfPage[]
  revision: Ref<number>
  permitted: () => boolean
  queue: PdfRasterQueue
  focus: () => void
  report: (reason: unknown) => void
}) {
  interface TextLayer {
    pdf: FPdf; studio: OfficeStudio; userId: string; page: PdfPage; revision: number; spans: readonly PdfTextSpan[]
    controller: AbortController; loaded: boolean
  }
  const layers = new Map<string, TextLayer>()
  const layerVersion = shallowRef(0)
  const layer = computed(() => { void layerVersion.value; return layers.get(options.page()?.id ?? '') })
  const selection = shallowRef<PdfTextSelection>()

  const allowed = () => {
    const pdf = options.pdf(), studio = options.studio()
    return !studio.isDisposed && options.permitted() && pdf.can('view') && pdf.can('copy')
      && !studio.getCommandDisabledReasons(PDF_COMMANDS.readText, pdf.getId()).length
  }
  function valid(owner: TextLayer): boolean {
    return !owner.controller.signal.aborted && owner.pdf === options.pdf() && owner.studio === options.studio()
      && owner.studio.currentUserId === owner.userId && options.revision.value === owner.revision && allowed()
      && owner.pdf.getRevision() === owner.revision
  }
  function current(owner: TextLayer): boolean { return valid(owner) && owner.loaded && owner.page === options.page() }

  // Keep only mounted pages. Activating a visible neighbor can use its text on the
  // first pointer gesture; scrolling away cancels its queued native extraction.
  watch([options.pdf, options.studio, () => options.studio().currentUserId, options.page, options.revision, allowed,
    () => options.visiblePages?.()], () => {
    const pdf = options.pdf(), studio = options.studio(), page = options.page(), revision = options.revision.value
    const candidates = allowed() && page ? [page, ...(options.visiblePages?.() ?? []).filter(candidate => candidate.id !== page.id)] : []
    const pages = new Map(candidates.map(page => [page.id, page]))
    for (const [id, owner] of layers) {
      // A completed text layer belongs to the immutable page. A task still
      // awaiting the Worker must be restarted under the new document revision.
      if (pages.get(id) === owner.page && owner.loaded) owner.revision = revision
      if (pages.get(id) !== owner.page || !valid(owner)) { owner.controller.abort(); layers.delete(id) }
    }
    for (const [id, candidate] of pages) {
      if (layers.has(id)) continue
      const owner: TextLayer = { pdf, studio, userId: studio.currentUserId, page: candidate, revision,
        spans: [], controller: new AbortController(), loaded: false }
      layers.set(id, owner)
      const { signal } = owner.controller
      void options.queue.run(() => pdf.getPageText(id, { signal }), signal, id !== page?.id).then(spans => {
        if (layers.get(id) !== owner || !valid(owner)) return
        owner.spans = spans
        owner.loaded = true
        layerVersion.value++
      }).catch(reason => {
        if (valid(owner) && options.page()?.id === id) options.report(reason)
      })
    }
    layerVersion.value++
  }, { immediate: true, flush: 'sync' })
  watch([options.pdf, options.studio, () => options.studio().currentUserId, options.page, options.revision, allowed],
    () => { selection.value = undefined }, { flush: 'sync' })
  onScopeDispose(() => { for (const owner of layers.values()) owner.controller.abort(); layers.clear() })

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
    ready: computed(() => {
      // Completion updates the same owner in place. A computed returning that
      // owner alone cannot notify dependents when its identity is unchanged.
      void layerVersion.value
      const active = layer.value
      return !!active?.spans.length && current(active)
    }),
    readyOnPage(pageId: string): boolean {
      void layerVersion.value
      const owner = layers.get(pageId)
      return !!owner?.loaded && !!owner.spans.length && valid(owner)
    },
    rectangles: computed(() => {
      const text = layer.value, range = selection.value
      return text && range && current(text) ? pdfSelectionRectangles(text.spans, range) : []
    }),
    start, move, selectAll, step, copy, selectedText,
    clear: () => { selection.value = undefined },
  }
}
