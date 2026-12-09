import { onBeforeUnmount, watch } from 'vue'
import type { OfficeStudio } from '../../api/office-studio.ts'
import type { FPdf, PdfContentObject, PdfPoint } from '../../api/pdf-facade.ts'
import type { PdfPage } from '../../features/pdf/pdf-page-plan.ts'
import { pdfClipboardObjectBounds, pdfClipboardObjectText } from '../../features/pdf/pdf-object-clipboard.ts'
import { pdfObjectFromClipboardHtml, readPdfClipboard, writePdfObjectClipboard, type PdfBrowserClipboardContent } from './pdf-browser-clipboard.ts'

interface PdfClipboardHost {
  pdf(): FPdf
  studio(): OfficeStudio
  page(): PdfPage | undefined
  selection(): PdfContentObject | undefined
  editable(): boolean
  visible(): boolean
  browser(): Window | null | undefined
  prepare(): boolean
  canCopy(): boolean
  canCut(): boolean
  canPaste(): boolean
  copyText(): void
  removed(): void
  select(id: string): void
  report(reason: unknown): void
}

export function usePdfClipboard(host: PdfClipboardHost) {
  let pending: AbortController | undefined
  const stop = () => { pending?.abort(); pending = undefined }
  function capture(allowed: () => boolean) {
    stop()
    const pdf = host.pdf(), studio = host.studio(), page = host.page()
    if (!page || !allowed() || studio.isDisposed) return
    const controller = new AbortController()
    pending = controller
    const userId = studio.currentUserId, revision = pdf.getRevision(), selectionId = host.selection()?.id
    const sameView = () => !studio.isDisposed && host.visible() && host.studio() === studio && host.pdf() === pdf
      && studio.currentUserId === userId && host.page()?.id === page.id
    const current = () => pending === controller && !controller.signal.aborted && sameView() && allowed()
      && host.selection()?.id === selectionId && pdf.getRevision() === revision
    const finish = () => { if (pending === controller) pending = undefined }
    return { pdf, page, selectionId, controller, sameView, current, finish }
  }

  async function copy(cut = false): Promise<void> {
    const allowed = cut ? host.canCut : host.canCopy
    if (!allowed() || cut && !host.prepare()) return
    const selected = host.selection()
    if (!selected) { if (!cut) host.copyText(); return }
    const owner = capture(allowed)
    if (!owner?.selectionId) return
    try {
      const clipboard = host.browser()?.navigator.clipboard
      if (!clipboard?.write || typeof ClipboardItem === 'undefined') throw new Error('浏览器未提供 PDF 对象剪贴板访问。')
      const data = owner.pdf.copyContentObject(owner.page.id, owner.selectionId, { signal: owner.controller.signal }).then(payload => {
        if (!payload || !owner.current()) throw new DOMException('PDF clipboard selection changed.', 'AbortError')
        return payload
      })
      await writePdfObjectClipboard(clipboard, data, pdfClipboardObjectText(selected))
      if (cut && owner.current() && owner.pdf.removeContentObject(owner.page.id, owner.selectionId) && owner.sameView()) host.removed()
    } catch (reason) { if (owner.current()) host.report(reason) }
    finally { owner.finish() }
  }

  async function paste(at: PdfPoint, incoming?: PdfBrowserClipboardContent): Promise<void> {
    if (!host.canPaste() || !host.prepare()) return
    const owner = capture(host.canPaste)
    if (!owner) return
    try {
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
      if (id && owner.sameView() && host.editable()) host.select(id)
    } catch (reason) { if (owner.current()) host.report(reason) }
    finally { owner.finish() }
  }

  watch([host.pdf, host.studio, () => host.page()?.id, () => host.studio().currentUserId, () => host.selection()?.id, host.editable, host.visible], stop, { flush: 'sync' })
  onBeforeUnmount(stop)
  return { copy, paste }
}
