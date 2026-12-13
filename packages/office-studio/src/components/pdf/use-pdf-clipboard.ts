import { onScopeDispose, watch } from 'vue'
import type { OfficeStudio } from '../../api/office-studio.ts'
import type { FPdf, PdfContentObject, PdfPoint } from '../../api/pdf-facade.ts'
import type { PdfPage } from '../../features/pdf/pdf-page-plan.ts'
import { clearPdfSessionClipboard, pdfClipboardObjectBounds, pdfClipboardObjectText, pdfSessionClipboard,
  pdfSessionPasteBounds, replacePdfSessionClipboard, type PdfSessionClipboard } from '../../features/pdf/pdf-object-clipboard.ts'
import { pdfClipboardMarker, pdfObjectFromClipboardHtml, readPdfClipboard, writePdfObjectClipboard, type PdfBrowserClipboardContent } from './pdf-browser-clipboard.ts'

interface PdfClipboardHost {
  pdf(): FPdf
  studio(): OfficeStudio
  page(): PdfPage | undefined
  selection(): PdfContentObject | undefined
  editable(): boolean
  visible(): boolean
  browser(): Window | null | undefined
  canCopy(): boolean
  sourceAllowed(pdf: FPdf, studio: OfficeStudio): boolean
  canCut(): boolean
  canPaste(): boolean
  removed(): void
  select(id: string): void
  report(reason: unknown): void
}

export function usePdfClipboard(host: PdfClipboardHost) {
  let disposed = false
  let pending: AbortController | undefined
  const stop = () => { pending?.abort(); pending = undefined }
  function capture(allowed: () => boolean) {
    stop()
    const pdf = host.pdf(), studio = host.studio(), page = host.page()
    if (!page || !allowed() || studio.isDisposed) return
    const controller = new AbortController()
    pending = controller
    const userId = studio.currentUserId, revision = pdf.getRevision(), selectionId = host.selection()?.id
    const sameView = () => !disposed && !studio.isDisposed && host.visible() && host.studio() === studio && host.pdf() === pdf
      && studio.currentUserId === userId && host.page()?.id === page.id
    const ownsSelection = () => pending === controller && !controller.signal.aborted && sameView() && host.selection()?.id === selectionId
    const current = () => ownsSelection() && allowed() && pdf.getRevision() === revision
    const finish = () => { if (pending === controller) pending = undefined }
    return { studio, userId, pdf, page, selectionId, revision, controller, sameView, ownsSelection, current, finish }
  }

  async function copy(cut = false): Promise<void> {
    const allowed = cut ? host.canCut : host.canCopy
    if (!allowed()) return
    const selected = host.selection()
    if (!selected || cut && selected.locked) return
    const owner = capture(allowed)
    if (!owner?.selectionId) return
    const { studio, userId, pdf, page, selectionId } = owner
    const sourceAllowed = host.sourceAllowed
    const valid = () => !studio.isDisposed && studio.currentUserId === userId && sourceAllowed(pdf, studio)
    try {
      const marker = Array.from(crypto.getRandomValues(new Uint32Array(4)), n => n.toString(16).padStart(8, '0')).join('')
      const { width, height, rotation } = page
      let entry: PdfSessionClipboard | undefined
      const data = pdf.copyContentObject(page.id, selectionId, { signal: owner.controller.signal }).then(payload => {
        if (!payload || !owner.current() || !valid()) throw new DOMException('PDF clipboard selection changed.', 'AbortError')
        // Deleting the object may synchronously clear selection and cancel its capture.
        if (cut && (!pdf.removeContentObject(page.id, selectionId) || !owner.sameView() || !valid())) {
          throw new DOMException('PDF cut was not applied.', 'AbortError')
        }
        entry = { data: payload, frame: { width, height, rotation }, sourceId: pdf.getId(), userId,
          marker, lifetime: new AbortController(), pasted: 0, mirrored: false, valid }
        replacePdfSessionClipboard(studio, entry)
        if (cut && owner.ownsSelection()) host.removed()
        return payload
      })
      // Start the optional system write within the user gesture. Its permission
      // prompt must not block in-app copy, cut or a subsequent paste.
      try {
        const clipboard = host.browser()?.navigator.clipboard
        if (clipboard?.write && typeof ClipboardItem !== 'undefined') {
          const current = () => !!entry && !entry.lifetime.signal.aborted && valid() && owner.sameView()
            && pdf.getRevision() === owner.revision + (cut ? 1 : 0)
            && (cut || !owner.controller.signal.aborted && host.selection()?.id === selectionId && allowed())
          void writePdfObjectClipboard(clipboard, data, pdfClipboardObjectText(selected), current, marker)
            .then(() => { if (entry) entry.mirrored = true }, () => { /* Keep the authorized in-app snapshot. */ })
        }
      } catch { /* Clipboard access itself may be denied by the embedding document. */ }
      await data
    } catch (reason) { if (owner.current()) host.report(reason) }
    finally { owner.finish() }
  }

  function clear(): void {
    stop()
    clearPdfSessionClipboard(host.studio())
  }

  function hasLocalOnly(): boolean {
    return pdfSessionClipboard(host.studio(), host.studio().currentUserId)?.mirrored === false
  }

  async function paste(at: PdfPoint, incoming?: PdfBrowserClipboardContent, explicit = false): Promise<void> {
    if (!host.canPaste()) return
    const owner = capture(host.canPaste)
    if (!owner) return
    try {
      const session = pdfSessionClipboard(owner.studio, owner.userId)
      const local = session && (!incoming || pdfClipboardMarker(incoming.html) === session.marker) ? session : undefined
      if (local) {
        if (!owner.current() || !local.valid()) return
        const { object } = local.data
        const bounds = pdfSessionPasteBounds(object.bounds, local.frame, owner.page, local.pasted, explicit ? at : undefined)
        const signal = AbortSignal.any([owner.controller.signal, local.lifetime.signal])
        const id = await owner.pdf.pasteContentObject(owner.page.id, { ...local.data, object: { ...object, bounds } }, { signal })
        if (id && !local.lifetime.signal.aborted) {
          local.pasted++
          if (owner.ownsSelection() && host.editable()) host.select(id)
        }
        return
      }
      const content = incoming ?? await readPdfClipboard(host.browser()?.navigator.clipboard)
      if (!owner.current()) return
      if (!content) {
        if (!incoming && !host.browser()?.navigator.clipboard?.read) throw new Error('浏览器未提供剪贴板读取。')
        return
      }
      const data = pdfObjectFromClipboardHtml(content.html)
      const [x, y] = at
      const options = { signal: owner.controller.signal }
      let id: string | null = null
      if (data) {
        const bounds = pdfClipboardObjectBounds(data.object.bounds, x, y)
        id = await owner.pdf.pasteContentObject(owner.page.id, { ...data, object: { ...data.object, bounds } }, options)
      } else if (content.image) {
        id = await owner.pdf.addImage(owner.page.id, content.image, pdfClipboardObjectBounds([0, 0, .35, .25], x, y), options)
      } else if (content.text) {
        const lines = content.text.split('\n', 18)
        const bounds = pdfClipboardObjectBounds([0, 0, .5, Math.min(.55, .05 * lines.length + .03)], x, y)
        id = owner.pdf.addContentObject(owner.page.id, { kind: 'text', text: content.text, bounds })
      }
      if (id && owner.ownsSelection() && host.editable()) {
        if (incoming && session && session === pdfSessionClipboard(owner.studio, owner.userId)) clearPdfSessionClipboard(owner.studio)
        host.select(id)
      }
    } catch (reason) { if (owner.current()) host.report(reason) }
    finally { owner.finish() }
  }

  watch([host.pdf, host.studio, () => host.page()?.id, () => host.studio().currentUserId, () => host.selection()?.id, host.editable, host.visible], stop, { flush: 'sync' })
  onScopeDispose(() => { disposed = true; stop() })
  return { copy, paste, clear, hasLocalOnly }
}
