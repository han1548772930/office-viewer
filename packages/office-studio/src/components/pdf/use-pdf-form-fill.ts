import { PdfFieldKind, PdfFieldValueKind } from '../../features/pdf/pdf-kinds.ts'
import { computed, nextTick, onScopeDispose, ref, shallowRef, watch, type Ref } from 'vue'
import { PDF_COMMANDS, type FPdf, type PdfFormField, type PdfFormValue } from '../../api/pdf-facade.ts'
import type { OfficeStudio } from '../../api/office-studio.ts'
import { pdfFormTabOrder, samePdfFormValue } from '../../features/pdf/pdf-form-model.ts'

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
  /** The host commits current input inside its cancellable page command, before switching pages. */
  navigate: (pageId: string) => boolean
  hasSubmitAction?: (pageId?: string) => boolean
  navigationLocked?: () => boolean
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
  let publishing = false
  let focusEpoch = 0
  let disposed = false

  const fields = computed(() => {
    void options.revision.value
    const pdf = options.pdf()
    if (!options.visible() || !pdf.can('view')) return []
    try { return pdf.getFormFields() } catch { return [] }
  })
  const pageFields = computed(() => fields.value.filter(field => field.pageId === options.pageId.value))
  const navigationFields = computed(() => pdfFormTabOrder(fields.value))
  const editableFields = computed(() => navigationFields.value.filter(field => !field.readOnly))
  const hasTargets = computed(() => editableFields.value.length > 0 || !!options.hasSubmitAction?.())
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
    const context = capture(field.id), previousId = selectedId.value, epoch = focusEpoch
    const crossing = options.pageId.value !== field.pageId
    if (crossing && (options.navigationLocked?.() || !options.navigate(field.pageId))) return false
    // A successful nested page command may have committed our old widget once.
    // Do not mistake that revision for a replacement widget, or accept unrelated edits.
    const expectedRevision = crossing && owner?.widgetId === previousId ? owner.revision : context.revision
    if (!canFill() || options.pageId.value !== field.pageId || options.pdf() !== context.pdf || options.studio() !== context.studio
      || context.studio.isDisposed || context.studio.currentUserId !== context.userId || options.revision.value !== expectedRevision
      || context.pdf.getRevision() !== expectedRevision || epoch !== focusEpoch || previousId !== selectedId.value) return false
    const fresh = fields.value.find(item => item.pageId === field.pageId && item.id === field.id)
    if (!fresh) return false
    const accepted = capture(fresh.id)
    focusEpoch++
    owner = accepted
    selectedId.value = fresh.id
    draft.value = fresh.value
    error.value = ''
    composing.value = false
    if (focus && !fresh.readOnly && current(accepted)) requestFocus()
    return true
  }

  function commit(): boolean {
    if (publishing) return false
    const field = selected.value, value = draft.value, context = owner
    if (!context) return true
    if (!field || !value || composing.value || !current(context)) return false
    if (samePdfFormValue(value, field.value)) { error.value = ''; return true }
    if (field.readOnly || context.studio.getCommandDisabledReasons(PDF_COMMANDS.setFormFieldValue, context.pdf.getId()).length) {
      error.value = '当前字段不可编辑。'
      return false
    }
    // A command subscriber can re-enter blur, save, Tab or even start a new draft.
    // Only this invocation may publish; never clear a replacement owner's input.
    publishing = true
    const stillEditing = () => owner === context && sameSession(context)
    try {
      if (!context.pdf.setFormFieldValue(field.fieldId, value)) {
        if (stillEditing()) error.value = '表单字段未修改。'
        return false
      }
      if (!stillEditing()) return false
      const updated = selected.value
      if (!updated) return false
      owner = capture(updated.id)
      if (draft.value !== value || composing.value) return false
      draft.value = updated.value
      error.value = ''
      return true
    } catch (reason) {
      if (stillEditing()) error.value = reason instanceof Error ? reason.message : '无法修改表单字段。'
      return false
    } finally { publishing = false }
  }

  function reachable(field: PdfFormField): boolean {
    return canFill() && !publishing && !composing.value && (field.pageId === options.pageId.value || !options.navigationLocked?.())
  }

  function select(id: string, expectedPage?: string): boolean {
    const field = fields.value.find(item => item.id === id)
    if (!field || expectedPage !== undefined && field.pageId !== expectedPage || !reachable(field)) return false
    if (field.pageId !== options.pageId.value) return load(field, !field.readOnly)
    const before = capture(selectedId.value), epoch = focusEpoch
    if (!commit() || !canFill() || epoch !== focusEpoch || options.pdf() !== before.pdf || options.studio() !== before.studio
      || before.studio.currentUserId !== before.userId || options.pageId.value !== field.pageId || before.widgetId !== selectedId.value) return false
    return load(field, !field.readOnly)
  }

  function pickOnCanvas(id: string): boolean {
    // Only the field list may deliberately navigate to another page.
    if (!pageFields.value.some(field => field.id === id) || !select(id)) return false
    const field = selected.value
    if (!field || field.id !== id) return false
    if (field.readOnly || !field.onValue || field.value.kind !== PdfFieldValueKind.BUTTON) return true
    if (field.kind === PdfFieldKind.CHECKBOX) return change({ kind: 'button', name: field.value.name === field.onValue ? null : field.onValue }, true)
    if (field.kind === PdfFieldKind.RADIO) return change({ kind: 'button', name: field.onValue }, true)
    return true
  }

  function adjacent(direction: -1 | 1): PdfFormField | undefined {
    const values = editableFields.value
    if (!values.length) return
    const index = values.findIndex(field => field.id === selectedId.value)
    return values[index < 0 ? (direction === 1 ? 0 : values.length - 1) : (index + direction + values.length) % values.length]
  }

  function canNavigate(direction: -1 | 1): boolean {
    const target = adjacent(direction)
    return !!target && reachable(target)
  }

  function navigate(direction: -1 | 1): boolean {
    const target = adjacent(direction)
    return !!target && select(target.id)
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
    if (!hasTargets.value || disposed || !options.enabled.value || !options.visible() || !options.permitted() || !options.pdf().can('view')) return false
    const context = capture(selectedId.value), pageId = options.pageId.value
    options.stopOtherTools()
    if (disposed || context.pdf !== options.pdf() || context.studio !== options.studio() || context.studio.isDisposed
      || context.userId !== context.studio.currentUserId || context.revision !== options.revision.value
      || context.pdf.getRevision() !== context.revision || pageId !== options.pageId.value || active.value
      || !hasTargets.value || !options.enabled.value || !options.visible() || !options.permitted() || !context.pdf.can('view')) return false
    active.value = true
    const first = editableFields.value.find(field => field.pageId === pageId)
      ?? (options.hasSubmitAction?.(pageId) ? undefined : editableFields.value[0])
    if (first) {
      if (load(first, true)) return true
      if (context.pdf === options.pdf() && context.studio === options.studio() && context.userId === context.studio.currentUserId) stop(false, false)
      return false
    }
    else options.focus()
    return true
  }

  function reset(clear: boolean, actionId?: string): boolean {
    if (publishing || !canFill() || composing.value || (actionId === undefined && !editableFields.value.length)) return false
    const epoch = focusEpoch, originalDraft = draft.value
    const context = capture(selectedId.value), command = clear ? PDF_COMMANDS.clearFormFields : PDF_COMMANDS.resetFormFields
    if (context.studio.getCommandDisabledReasons(command, context.pdf.getId()).length) return false
    publishing = true
    try {
      const changed = clear ? context.pdf.clearFormFields()
        : actionId === undefined ? context.pdf.resetFormFields() : context.pdf.resetFormByAction(actionId)
      if (changed && epoch === focusEpoch && draft.value === originalDraft && sameSession(context)) {
        const field = fields.value.find(item => item.id === selectedId.value)
        if (field) load(field, !field.readOnly)
      }
      return changed
    } catch (reason) { options.report(reason); return false }
    finally { publishing = false }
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

  return { active, fields, hasTargets, navigationFields, pageFields, editableFields, selected, draft, focusRequest, properties, error, composing,
    toggle, select, pickOnCanvas, reachable, canNavigate, navigate, stop, reset, commit, change, cancelDraft, releaseField }
}
