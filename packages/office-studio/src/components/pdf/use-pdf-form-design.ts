import { PdfFieldKind } from '../../features/pdf/pdf-kinds.ts'
import { nextTick, onScopeDispose, ref, shallowRef, watch, type Ref } from 'vue'
import { PDF_COMMANDS, type FPdf, type PdfFormDesignChange, type PdfFormDesignField, type PdfFormDesignWidget, type PdfFormField,
  type PdfFormKind, type PdfRectangle } from '../../api/pdf-facade.ts'
import type { OfficeStudio } from '../../api/office-studio.ts'
import type { PdfRasterQueue } from './pdf-raster-queue.ts'

interface Context { pdf: FPdf; studio: OfficeStudio; userId: string; revision: number }
export interface PdfFormDesignDraft { id: string; name: string; kind: PdfFormKind; widgets: readonly PdfFormDesignWidget[] }

export function usePdfFormDesign(options: {
  pdf: () => FPdf; studio: () => OfficeStudio; pageId: Ref<string>; revision: Ref<number>; enabled: Ref<boolean>; active: Ref<boolean>
  queue: PdfRasterQueue; fields: () => readonly PdfFormField[]; focus: () => void; captureFocus?: () => () => void
  stopOtherTools: () => void; report: (reason: unknown) => void
}) {
  const active = options.active, drawing = ref(false), dialogOpen = ref(false), busy = ref(false), error = ref('')
  const draft = shallowRef<PdfFormDesignDraft>()
  const selected = shallowRef<PdfFormField>()
  let context: Context | undefined
  let afterClose: { owner: Context; focus: () => void } | undefined
  let task: AbortController | undefined
  let disposed = false

  function capture(): Context {
    const studio = options.studio()
    return { studio, pdf: options.pdf(), userId: studio.currentUserId, revision: options.revision.value }
  }

  function available(owner: Context): boolean {
    return !disposed && options.enabled.value && !owner.studio.isDisposed && owner.studio === options.studio() && owner.pdf === options.pdf()
      && owner.userId === owner.studio.currentUserId && owner.pdf.can('view') && owner.pdf.can('edit')
      && owner.studio.getCommandDisabledReasons(PDF_COMMANDS.designFormFields, owner.pdf.getId()).length === 0
  }

  function current(owner: Context): boolean {
    return available(owner) && owner.revision === options.revision.value && owner.pdf.getRevision() === owner.revision
  }

  function cancel(): void {
    const pending = task
    task = undefined
    busy.value = false
    afterClose = dialogOpen.value && context && current(context)
      ? { owner: context, focus: options.captureFocus?.() ?? options.focus } : undefined
    draft.value = undefined
    dialogOpen.value = drawing.value = false
    error.value = ''
    pending?.abort()
  }

  function closed(): void {
    const restore = afterClose
    afterClose = undefined
    if (restore && !dialogOpen.value && current(restore.owner)) restore.focus()
  }

  function stop(): void { cancel(); active.value = false; selected.value = undefined; context = undefined }

  function enable(): boolean {
    const owner = capture(), pageId = options.pageId.value
    if (!current(owner)) return false
    if (!active.value) options.stopOtherTools()
    if (!current(owner) || pageId !== options.pageId.value) return false
    context = owner
    active.value = true
    options.focus()
    return true
  }

  function toggle(): boolean {
    if (!active.value) return enable()
    const owner = context
    if (busy.value || !owner || !current(owner)) return false
    const dialog = dialogOpen.value
    stop()
    if (!dialog && current(owner)) options.focus()
    return true
  }

  function begin(kind: PdfFormKind): boolean {
    if (busy.value || dialogOpen.value || !enable()) return false
    cancel()
    selected.value = undefined
    const used = new Set(options.fields().map(field => field.name))
    let index = 1
    while (used.has(`Field_${index}`)) index++
    draft.value = { id: `field-design-${globalThis.crypto.randomUUID()}`, kind, name: `Field_${index}`, widgets: [] }
    drawing.value = true
    return true
  }

  function place(rectangle: PdfRectangle): void {
    const owner = context, value = draft.value, pageId = options.pageId.value
    if (!owner || !value || !drawing.value || !pageId || !current(owner) || value.widgets.length >= 1024) return
    const { x, y, width, height } = rectangle
    const widget: PdfFormDesignWidget = { pageId, bounds: [x, y, Math.min(1, x + width), Math.min(1, y + height)],
      ...(value.kind === PdfFieldKind.RADIO ? { onValue: `Option${value.widgets.length + 1}` } : {}) }
    draft.value = { ...value, widgets: [...value.widgets, widget] }
    drawing.value = false
    dialogOpen.value = true
  }

  function addPlacement(): void {
    if (!context || !current(context) || !draft.value || draft.value.widgets.length >= 1024 || busy.value) return
    afterClose = { owner: context, focus: options.captureFocus?.() ?? options.focus }
    drawing.value = true
    dialogOpen.value = false
  }

  function pick(id: string): boolean {
    if (!active.value || !context || !current(context) || busy.value) return false
    const field = id ? options.fields().find(field => field.id === id && field.pageId === options.pageId.value) : undefined
    if (id && !field) return false
    selected.value = field
    options.focus()
    return true
  }

  async function apply(change: PdfFormDesignChange, newId?: string): Promise<void> {
    const owner = context
    if (!owner || !current(owner) || task) return
    const execution = new AbortController(), { signal } = execution
    task = execution
    busy.value = true
    error.value = ''
    try {
      const changed = await options.queue.run(() => {
        if (!current(owner)) throw new DOMException('PDF 表单设计已取消。', 'AbortError')
        return owner.pdf.designFormFields(change, { signal })
      }, signal, false)
      if (task !== execution || !available(owner)) return
      if (!changed) { error.value = '表单设计未修改。'; return }
      const accepted = capture()
      context = accepted
      const focus = !dialogOpen.value
      cancel()
      selected.value = newId ? options.fields().find(field => field.designId === newId && field.pageId === options.pageId.value) : undefined
      const restoreFocus = options.captureFocus?.() ?? options.focus
      if (focus) void nextTick(() => { if (context === accepted && current(accepted)) restoreFocus() })
    } catch (reason) {
      if (task === execution && current(owner) && !(reason instanceof DOMException && reason.name === 'AbortError')) {
        if (dialogOpen.value) error.value = reason instanceof Error ? reason.message : '无法设计 PDF 字段。'
        else options.report(reason)
      }
    } finally {
      if (task === execution) { task = undefined; busy.value = false; if (!current(owner)) stop() }
    }
  }

  function submit(field: PdfFormDesignField): void {
    if (dialogOpen.value && draft.value?.id === field.id) void apply({ fields: [field] }, field.id)
  }

  function remove(): boolean {
    const id = selected.value?.designId
    if (!id || !active.value || !context || !current(context) || task || selected.value?.pageId !== options.pageId.value) return false
    void apply({ removeFieldIds: [id] })
    return true
  }

  watch([options.pdf, options.studio, () => options.studio().currentUserId, options.enabled], () => {
    if (context && !available(context)) stop()
  })
  watch(options.revision, () => {
    if (!context || task || current(context)) return
    if (!available(context)) { stop(); return }
    cancel()
    context = capture()
    selected.value = undefined
  })
  watch(options.pageId, id => { if (selected.value?.pageId !== id) selected.value = undefined })
  onScopeDispose(() => { disposed = true; stop(); afterClose = undefined })
  return { active, drawing, dialogOpen, draft, busy, error, selected, toggle, begin, place, addPlacement, pick, submit, remove, stop, close: cancel, closed }
}
