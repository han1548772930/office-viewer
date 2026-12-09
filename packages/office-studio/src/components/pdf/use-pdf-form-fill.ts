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
  navigate: (pageId: string) => void
  focus: () => void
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
    return active.value && options.visible() && options.enabled.value && options.pdf().can('view') && options.permitted()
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

  function load(field: PdfFormField, focus: boolean): void {
    focusEpoch++
    const context = capture(field.id)
    owner = context
    selectedId.value = field.id
    draft.value = field.value
    error.value = ''
    composing.value = false
    if (options.pageId.value !== field.pageId) options.navigate(field.pageId)
    if (focus && current(context)) requestFocus()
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
    if (!canFill() || !commit()) return false
    const field = fields.value.find(item => item.id === id)
    if (!field) return false
    load(field, !field.readOnly)
    return true
  }

  function pickOnCanvas(id: string): void {
    if (!select(id)) return
    const field = selected.value
    if (!field || field.readOnly || !field.onValue || field.value.kind !== 'button') return
    if (field.kind === 'checkbox') change({ kind: 'button', name: field.value.name === field.onValue ? null : field.onValue }, true)
    if (field.kind === 'radio') change({ kind: 'button', name: field.onValue }, true)
  }

  function navigate(direction: -1 | 1): void {
    const values = editableFields.value
    if (!canFill() || !values.length) return
    const index = values.findIndex(field => field.id === selectedId.value)
    const target = index < 0 ? (direction === 1 ? 0 : values.length - 1) : (index + direction + values.length) % values.length
    select(values[target]!.id)
  }

  function stop(commitDraft = false, restoreFocus = true): boolean {
    if (commitDraft && !commit()) return false
    const before = capture(selectedId.value)
    discard()
    active.value = false
    const epoch = focusEpoch
    if (restoreFocus) void nextTick(() => {
      if (epoch === focusEpoch && !active.value && !before.studio.isDisposed && before.pdf === options.pdf() && before.studio === options.studio()
        && before.userId === before.studio.currentUserId && before.revision === options.revision.value && options.visible()) options.focus()
    })
    return true
  }

  function toggle(): void {
    if (active.value) { stop(true); return }
    if (!options.enabled.value || !options.visible() || !options.permitted()) return
    options.stopOtherTools()
    active.value = true
    const first = editableFields.value.find(field => field.pageId === options.pageId.value) ?? editableFields.value[0]
    if (first) load(first, true)
    else options.focus()
  }

  function reset(clear: boolean): void {
    if (!canFill() || composing.value) return
    const context = capture(selectedId.value), command = clear ? PDF_COMMANDS.clearFormFields : PDF_COMMANDS.resetFormFields
    if (context.studio.getCommandDisabledReasons(command, context.pdf.getId()).length) return
    try {
      const changed = clear ? context.pdf.clearFormFields() : context.pdf.resetFormFields()
      if (changed && context.pdf === options.pdf() && context.userId === options.studio().currentUserId && canFill()) {
        const field = fields.value.find(item => item.id === selectedId.value)
        if (field) load(field, !field.readOnly)
      }
    } catch (reason) { options.report(reason) }
  }

  function change(value: PdfFormValue, immediate = false): void {
    if (!owner || !sameSession(owner) || selected.value?.readOnly) return
    draft.value = value
    if (current(owner)) error.value = ''
    if (immediate) commit()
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
  onScopeDispose(discard)

  return { active, fields, pageFields, editableFields, selected, draft, focusRequest, properties, error, composing,
    toggle, select, pickOnCanvas, navigate, stop, reset, commit, change, cancelDraft, releaseField }
}
