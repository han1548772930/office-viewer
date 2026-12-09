import { computed, nextTick, onScopeDispose, ref, shallowRef, watch, type Ref } from 'vue'
import { PDF_COMMANDS, type FPdf, type PdfFormField, type PdfFormValue } from '../../api/pdf-facade.ts'
import type { OfficeStudio } from '../../api/office-studio.ts'
import { samePdfFormValue } from '../../features/pdf/pdf-form-model.ts'

interface FormOwner { pdf: FPdf; studio: OfficeStudio; userId: string; revision: number; widgetId: string; initialValue?: PdfFormValue }

export function usePdfFormFill(options: {
  pdf: () => FPdf
  studio: () => OfficeStudio
  revision: Ref<number>
  pageId: Ref<string>
  enabled: Ref<boolean>
  permitted: () => boolean
  active: Ref<boolean>
  visible: () => boolean
  navigate: (pageId: string) => boolean
  focus: () => void
  captureFocus?: () => () => void
  stopOtherTools: () => void
  report: (reason: unknown) => void
}) {
  const active = options.active
  const selectedId = ref('')
  const properties = ref(false)
  const error = ref('')
  const draft = shallowRef<PdfFormValue>()
  const focusRequest = ref(0)
  const composing = ref(false)
  let owner: FormOwner | undefined
  let focusEpoch = 0
  let disposed = false

  const fields = computed(() => {
    void options.revision.value
    const pdf = options.pdf()
    if (!options.visible() || !pdf.can('view')) return []
    try { return pdf.getFormFields() } catch { return [] }
  })
  const pageFields = computed(() => fields.value.filter(field => field.pageId === options.pageId.value))
  const editableFields = computed(() => fields.value.filter(field => !field.readOnly))
  const selected = computed(() => fields.value.find(field => field.id === selectedId.value))

  function capture(widgetId: string): FormOwner {
    const studio = options.studio()
    return { pdf: options.pdf(), studio, userId: studio.currentUserId, revision: options.revision.value, widgetId,
      initialValue: fields.value.find(field => field.id === widgetId)?.value }
  }

  function canFill(): boolean {
    return !disposed && active.value && options.visible() && options.enabled.value && options.pdf().can('view') && options.permitted()
  }

  function sameSession(context: FormOwner): boolean {
    return canFill() && !context.studio.isDisposed && context.pdf === options.pdf() && context.studio === options.studio()
      && context.userId === context.studio.currentUserId && context.widgetId === selectedId.value
      && selected.value?.pageId === options.pageId.value
  }

  function current(context: FormOwner): boolean {
    return sameSession(context) && context.revision === options.revision.value && context.pdf.getRevision() === context.revision
  }

  function discard(): void {
    focusEpoch++
    owner = undefined
    selectedId.value = ''
    draft.value = undefined
    error.value = ''
    composing.value = false
  }

  function requestFocus(): void { focusRequest.value++ }

  function load(field: PdfFormField, focus: boolean): boolean {
    const context = capture(field.id)
    if (options.pageId.value !== field.pageId && !options.navigate(field.pageId)) return false
    if (!canFill() || options.pageId.value !== field.pageId || options.pdf() !== context.pdf || options.studio() !== context.studio
      || context.studio.isDisposed || context.studio.currentUserId !== context.userId || options.revision.value !== context.revision
      || context.pdf.getRevision() !== context.revision) return false
    focusEpoch++
    owner = context
    selectedId.value = field.id
    draft.value = field.value
    error.value = ''
    composing.value = false
    if (focus && current(context)) requestFocus()
    return true
  }

  function commit(): boolean {
    const field = selected.value, value = draft.value, context = owner
    if (!field || !value || !context) return true
    if (composing.value || !current(context)) return false
    if (samePdfFormValue(value, field.value)) { error.value = ''; return true }
    if (field.readOnly || context.studio.getCommandDisabledReasons(PDF_COMMANDS.setFormFieldValue, context.pdf.getId()).length) {
      error.value = '当前字段不可编辑。'
      return false
    }
    try {
      if (!context.pdf.setFormFieldValue(field.fieldId, value)) {
        error.value = '表单字段未修改。'
        return false
      }
      if (owner !== context || selectedId.value !== context.widgetId) return true
      if (context.pdf === options.pdf() && context.studio === options.studio() && context.userId === context.studio.currentUserId && canFill()) {
        const updated = fields.value.find(item => item.id === context.widgetId)
        if (updated) { owner = capture(updated.id); draft.value = updated.value; error.value = ''; return true }
      }
      discard()
      return true
    } catch (reason) {
      error.value = reason instanceof Error ? reason.message : '无法修改表单字段。'
      return false
    }
  }

  function select(id: string): boolean {
    const before = capture(selectedId.value), pageId = options.pageId.value
    if (!canFill() || !fields.value.some(field => field.id === id) || !commit() || !canFill()
      || options.pdf() !== before.pdf || options.studio() !== before.studio || before.studio.currentUserId !== before.userId
      || options.pageId.value !== pageId || before.widgetId !== selectedId.value) return false
    const field = fields.value.find(item => item.id === id)
    if (!field) return false
    return load(field, !field.readOnly)
  }

  function pickOnCanvas(id: string): boolean {
    // Only the field list may deliberately navigate to another page.
    if (!pageFields.value.some(field => field.id === id) || !select(id)) return false
    const field = selected.value
    if (!field || field.id !== id) return false
    if (field.readOnly || !field.onValue || field.value.kind !== 'button') return true
    if (field.kind === 'checkbox') return change({ kind: 'button', name: field.value.name === field.onValue ? null : field.onValue }, true)
    if (field.kind === 'radio') return change({ kind: 'button', name: field.onValue }, true)
    return true
  }

  function navigate(direction: -1 | 1): boolean {
    const values = editableFields.value
    if (!canFill() || !values.length) return false
    const index = values.findIndex(field => field.id === selectedId.value)
    const target = index < 0 ? (direction === 1 ? 0 : values.length - 1) : (index + direction + values.length) % values.length
    return select(values[target]!.id)
  }

  function stop(commitDraft = false, restoreFocus = true): boolean {
    const before = capture(selectedId.value), pageId = options.pageId.value, sourceEpoch = focusEpoch, wasActive = active.value
    if (commitDraft && !commit()) return false
    if (commitDraft && (disposed || focusEpoch !== sourceEpoch || active.value !== wasActive || before.pdf !== options.pdf()
      || before.studio !== options.studio() || before.studio.isDisposed || before.userId !== before.studio.currentUserId
      || before.widgetId !== selectedId.value || pageId !== options.pageId.value)) return false
    // A successful commit may advance the revision, but a different input
    // session created by its command callbacks must remain owned by that caller.
    const acceptedRevision = options.revision.value
    discard()
    active.value = false
    const epoch = focusEpoch, restore = options.captureFocus?.() ?? options.focus
    if (restoreFocus) void nextTick(() => {
      if (!disposed && epoch === focusEpoch && !active.value && !before.studio.isDisposed && before.pdf === options.pdf() && before.studio === options.studio()
        && before.userId === before.studio.currentUserId && acceptedRevision === options.revision.value && pageId === options.pageId.value
        && before.pdf.getRevision() === acceptedRevision && options.visible()) restore()
    })
    return true
  }

  function toggle(): boolean {
    if (active.value) return stop(true)
    if (disposed || !options.enabled.value || !options.visible() || !options.permitted() || !options.pdf().can('view')) return false
    const context = capture(selectedId.value), pageId = options.pageId.value
    options.stopOtherTools()
    if (disposed || context.pdf !== options.pdf() || context.studio !== options.studio() || context.studio.isDisposed
      || context.userId !== context.studio.currentUserId || context.revision !== options.revision.value
      || context.pdf.getRevision() !== context.revision || pageId !== options.pageId.value || active.value
      || !options.enabled.value || !options.visible() || !options.permitted() || !context.pdf.can('view')) return false
    active.value = true
    const first = editableFields.value.find(field => field.pageId === options.pageId.value) ?? editableFields.value[0]
    if (first) {
      if (load(first, true)) return true
      if (context.pdf === options.pdf() && context.studio === options.studio() && context.userId === context.studio.currentUserId) stop(false, false)
      return false
    }
    else options.focus()
    return true
  }

  function reset(clear: boolean): boolean {
    if (!canFill() || composing.value) return false
    const context = capture(selectedId.value), command = clear ? PDF_COMMANDS.clearFormFields : PDF_COMMANDS.resetFormFields
    if (context.studio.getCommandDisabledReasons(command, context.pdf.getId()).length) return false
    try {
      const changed = clear ? context.pdf.clearFormFields() : context.pdf.resetFormFields()
      if (changed && context.pdf === options.pdf() && context.userId === options.studio().currentUserId && canFill()) {
        const field = fields.value.find(item => item.id === selectedId.value)
        if (field) load(field, !field.readOnly)
      }
      return changed
    } catch (reason) { options.report(reason); return false }
  }

  function change(value: PdfFormValue, immediate = false): boolean {
    if (!owner || !sameSession(owner) || selected.value?.readOnly) return false
    draft.value = value
    if (current(owner)) error.value = ''
    return !immediate || commit()
  }

  function cancelDraft(): void {
    const field = selected.value
    if (field && canFill()) load(field, false)
    options.focus()
  }

  function releaseField(): void {
    if (commit()) { discard(); options.focus() }
  }

  watch([options.pdf, options.studio, () => options.studio().currentUserId, options.enabled, options.visible], () => {
    if (!owner || !current(owner)) stop(false, false)
  })
  watch(active, value => { if (!value && owner) discard() })
  watch(options.pdf, () => { properties.value = false })
  watch(options.pageId, id => { if (selected.value && selected.value.pageId !== id) discard() })
  function refresh(): void {
    const context = owner, field = selected.value, value = draft.value
    if (!context || current(context)) return
    if (!field || !value || !canFill() || context.pdf !== options.pdf() || context.studio !== options.studio()
      || context.studio.isDisposed || context.userId !== context.studio.currentUserId || field.pageId !== options.pageId.value) { discard(); return }
    // Rebase only when the field itself has not changed. A remote edit to another
    // field must not replace local text or reset an active composition.
    if (context.initialValue && samePdfFormValue(context.initialValue, field.value)) {
      owner = capture(field.id)
      error.value = ''
    } else if (!composing.value && context.initialValue && samePdfFormValue(value, context.initialValue)) load(field, false)
    else error.value = '此字段已被其他操作修改。当前输入已保留，请按 Esc 载入新值后继续。'
  }
  watch(options.revision, refresh)
  watch(composing, value => { if (!value) refresh() })
  onScopeDispose(() => { disposed = true; discard() })

  return { active, fields, pageFields, editableFields, selected, draft, focusRequest, properties, error, composing,
    toggle, select, pickOnCanvas, navigate, stop, reset, commit, change, cancelDraft, releaseField }
}
