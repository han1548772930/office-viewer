import { computed, nextTick, ref, shallowRef, watch, type Ref } from 'vue'
import type { OfficeStudio } from '../../api/office-studio.ts'
import { PDF_COMMANDS, type FPdf } from '../../api/pdf-facade.ts'
import type { PdfLinkTarget, PdfPageLink, PdfRectangle } from '../../features/pdf/pdf-link-model.ts'

interface LinkEditorContext {
  pdf: FPdf
  studio: OfficeStudio
  pageId: string
  revision: number
  userId: string
}

export interface PdfLinkDialogRequest {
  readonly rectangle: PdfRectangle
  readonly link?: PdfPageLink
}

type Session = {
  readonly owner: LinkEditorContext
  readonly dialog?: PdfLinkDialogRequest
}

export function usePdfLinkEditor(options: {
  pdf: () => FPdf
  studio: () => OfficeStudio
  pageId: Ref<string>
  revision: Ref<number>
  editable: Ref<boolean>
  visible: () => boolean
  focus: () => void
  report: (reason: unknown) => void
}) {
  const session = shallowRef<Session>()
  const error = ref('')
  let restoreAfterDialog: LinkEditorContext | undefined

  function context(): LinkEditorContext {
    const studio = options.studio()
    return { pdf: options.pdf(), studio, pageId: options.pageId.value, revision: options.revision.value, userId: studio.currentUserId }
  }

  function sameView(owner: LinkEditorContext): boolean {
    return options.visible() && !owner.studio.isDisposed && owner.studio === options.studio() && owner.pdf === options.pdf()
      && owner.userId === owner.studio.currentUserId && owner.pageId === options.pageId.value && owner.pdf.can('view')
  }

  function owns(owner: LinkEditorContext): boolean {
    return sameView(owner) && options.editable.value && owner.pdf.can('edit') && owner.revision === options.revision.value
      && owner.pdf.getRevision() === owner.revision
  }

  function commandEnabled(owner: LinkEditorContext, command: string): boolean {
    return owner.studio.getCommandDisabledReasons(command, owner.pdf.getId()).length === 0
  }

  function restore(owner: LinkEditorContext | undefined): void {
    if (owner && !session.value && sameView(owner) && owner.revision === options.revision.value) options.focus()
  }

  function cancel(restoreFocus = true): void {
    const before = session.value
    if (!before) return
    session.value = undefined
    error.value = ''
    const owner = restoreFocus && sameView(before.owner) ? context() : undefined
    if (before.dialog) restoreAfterDialog = owner
    else if (owner) void nextTick(() => restore(owner))
  }

  function closed(): void {
    const owner = restoreAfterDialog
    restoreAfterDialog = undefined
    restore(owner)
  }

  function openDialog(owner: LinkEditorContext, dialog: PdfLinkDialogRequest): void {
    restoreAfterDialog = undefined
    error.value = ''
    session.value = { owner, dialog }
  }

  function begin(): void {
    if (session.value) { cancel(); return }
    const owner = context()
    if (!owner.pageId || !owns(owner) || !commandEnabled(owner, PDF_COMMANDS.addLink)) return
    session.value = { owner }
    options.focus()
  }

  function place(rectangle: PdfRectangle): void {
    const before = session.value
    if (!before || before.dialog || !owns(before.owner)) return
    openDialog(before.owner, { rectangle })
  }

  function edit(link: PdfPageLink): void {
    const owner = context()
    if (owns(owner) && commandEnabled(owner, PDF_COMMANDS.updateLink)) openDialog(owner, { rectangle: link.rectangle, link })
  }

  function submit(rectangle: PdfRectangle, target: PdfLinkTarget): void {
    const before = session.value
    if (!before?.dialog || !owns(before.owner)) { cancel(false); return }
    const { pdf, pageId } = before.owner
    const link = before.dialog.link
    try {
      const changed = link ? pdf.updateLink(pageId, link.id, target) : pdf.addLink(pageId, rectangle, target)
      if (changed) cancel()
      else error.value = '链接命令未提交。'
    } catch (reason) {
      error.value = reason instanceof Error ? reason.message : '无法保存 PDF 链接。'
    }
  }

  function remove(link: PdfPageLink): void {
    const owner = context()
    if (!owns(owner)) return
    try {
      const removed = owner.pdf.removeLink(owner.pageId, link.id)
      if (removed && sameView(owner)) {
        const after = context()
        void nextTick(() => restore(after))
      }
    } catch (reason) { options.report(reason) }
  }

  watch([options.pdf, options.studio, () => options.studio().currentUserId, options.pageId, options.revision, options.editable, options.visible], () => {
    if (session.value && !owns(session.value.owner)) cancel(false)
  })

  return {
    drawing: computed(() => !!session.value && !session.value.dialog),
    dialog: computed(() => session.value?.dialog), error, begin, place, edit, submit, remove, cancel, closed,
  }
}
