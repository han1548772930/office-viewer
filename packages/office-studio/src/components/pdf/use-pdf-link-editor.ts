import { computed, nextTick, ref, shallowRef, watch, type Ref } from 'vue'
import type { OfficeStudio } from '../../api/office-studio.ts'
import { PDF_COMMANDS, type FPdf } from '../../api/pdf-facade.ts'
import type { PdfLinkAction, PdfPageLink, PdfRectangle } from '../../features/pdf/pdf-link-model.ts'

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

  function canContinue({ owner, dialog }: Session): boolean {
    return owns(owner) && commandEnabled(owner, dialog?.link ? PDF_COMMANDS.updateLink : PDF_COMMANDS.addLink)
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

  function begin(): boolean {
    if (session.value) { cancel(); return true }
    const owner = context()
    if (!owner.pageId || !owns(owner) || !commandEnabled(owner, PDF_COMMANDS.addLink)) return false
    session.value = { owner }
    options.focus()
    return true
  }

  function place(rectangle: PdfRectangle): void {
    const before = session.value
    if (!before || before.dialog || !canContinue(before)) return
    openDialog(before.owner, { rectangle })
  }

  function retarget(): void {
    const before = session.value
    if (!before || before.dialog) return
    const owner = context()
    if (before.owner.pdf !== owner.pdf || before.owner.studio !== owner.studio || before.owner.userId !== owner.userId
      || before.owner.revision !== owner.revision || !owns(owner) || !commandEnabled(owner, PDF_COMMANDS.addLink)) {
      cancel(false)
      return
    }
    session.value = { owner }
  }

  function edit(link: PdfPageLink): boolean {
    const owner = context()
    if (!owns(owner) || !commandEnabled(owner, PDF_COMMANDS.updateLink)) return false
    const current = owner.pdf.getLinks(owner.pageId).find(candidate => candidate.id === link.id)
    if (!current) return false
    openDialog(owner, { rectangle: current.rectangle, link: current })
    return true
  }

  function submit(rectangle: PdfRectangle, target: PdfLinkAction): void {
    const before = session.value
    if (!before?.dialog) return
    if (!owns(before.owner)) { cancel(false); return }
    if (!canContinue(before)) return
    const { pdf, pageId } = before.owner
    const link = before.dialog.link
    if ((target.kind === 'named' && link?.navigation === target.name)
      || (link?.target.kind === 'uri' && target.kind === 'uri' && link.target.url === target.url)
      || (link?.target.kind === 'page' && !link.navigation && target.kind === 'page' && link.target.pageId === target.pageId
        && JSON.stringify(link.target.destination) === JSON.stringify(target.destination))) {
      cancel()
      return
    }
    try {
      const changed = link ? pdf.updateLink(pageId, link.id, target) : pdf.addLink(pageId, rectangle, target)
      if (session.value !== before) return
      if (changed) cancel()
      else error.value = '链接命令未提交。'
    } catch (reason) {
      if (session.value === before) error.value = reason instanceof Error ? reason.message : '无法保存 PDF 链接。'
    }
  }

  function remove(link: PdfPageLink): boolean {
    const owner = context()
    if (!owns(owner) || !commandEnabled(owner, PDF_COMMANDS.removeLink)) return false
    try {
      const removed = owner.pdf.removeLink(owner.pageId, link.id)
      if (removed && sameView(owner)) {
        const after = context()
        void nextTick(() => restore(after))
      }
      return removed
    } catch (reason) { options.report(reason); return false }
  }

  watch(() => session.value && (session.value.dialog ? owns(session.value.owner) : canContinue(session.value)), allowed => {
    if (allowed === false && session.value) cancel(sameView(session.value.owner))
  })

  return {
    drawing: computed(() => !!session.value && !session.value.dialog),
    dialog: computed(() => session.value?.dialog), locked: computed(() => !!session.value && !canContinue(session.value)), error, begin, place, edit, submit, remove, cancel, closed, retarget,
  }
}
