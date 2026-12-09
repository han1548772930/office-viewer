import { shallowRef, watch } from 'vue'
import type { OfficeStudio } from '../../api/office-studio.ts'
import { PDF_COMMANDS, type FPdf, type PdfContentObject } from '../../api/pdf-facade.ts'

export function usePdfInlineText(host: {
  pdf: () => FPdf
  studio: () => OfficeStudio
  pageId: () => string
  revision: () => number
  allowed: () => boolean
  focus: () => void
  report: (reason: unknown) => void
}) {
  const draft = shallowRef<{ object: PdfContentObject; value: string; composing: boolean }>()
  let origin: { pdf: FPdf; studio: OfficeStudio; pageId: string; revision: number; userId: string } | undefined
  function current(): boolean {
    return !!origin && !origin.studio.isDisposed && origin.pdf === host.pdf() && origin.studio === host.studio()
      && origin.pageId === host.pageId() && origin.userId === origin.studio.currentUserId
      && host.allowed() && origin.pdf.can('edit') && origin.pdf.getRevision() === origin.revision
      && !origin.studio.getCommandDisabledReasons(PDF_COMMANDS.updateContentObject, origin.pdf.getId()).length
  }
  function clear(): void { origin = undefined; draft.value = undefined }
  function cancel(): void { clear(); host.focus() }
  function commit(focus = false): boolean {
    const editing = draft.value, owner = origin
    if (!editing || !owner) return true
    if (!current()) { clear(); return true }
    if (editing.composing) return false
    try {
      if (editing.value !== editing.object.text
        && !owner.pdf.updateContentObject(owner.pageId, editing.object.id, { text: editing.value })) return false
      clear()
      if (focus) host.focus()
      return true
    } catch (reason) { host.report(reason); return false }
  }
  function start(object: PdfContentObject): boolean {
    if (object.kind !== 'text' || !host.allowed() || !commit()) return false
    const studio = host.studio(), pdf = host.pdf()
    origin = { pdf, studio, revision: pdf.getRevision(), pageId: host.pageId(), userId: studio.currentUserId }
    if (!current()) { clear(); return false }
    draft.value = { object, value: object.text, composing: false }
    return true
  }
  function change(value: string): void { if (draft.value && current()) draft.value = { ...draft.value, value } }
  function composition(composing: boolean): void { if (draft.value) draft.value = { ...draft.value, composing } }
  watch([host.pdf, host.studio, host.pageId, host.revision, () => host.studio().currentUserId, host.allowed], () => {
    if (draft.value && !current()) clear()
  })
  return { draft, start, commit, cancel, change, composition }
}
