import { effectScope, nextTick, ref, shallowRef } from 'vue'
import { describe, expect, it } from 'vitest'
import type { FPdf, PdfFormField, PdfFormValue } from '../src/api/pdf-facade.ts'
import type { OfficeStudio } from '../src/api/office-studio.ts'
import { usePdfFormFill } from '../src/components/pdf/use-pdf-form-fill.ts'

function fixture(allowNavigation = true) {
  const field = (id: string, pageId: string): PdfFormField => ({ id, fieldId: id, designId: null, pageId, rotation: 0,
    bounds: [.1, .1, .5, .2], kind: 'text', name: id, label: id, value: { kind: 'text', text: 'Before' },
    defaultValue: null, readOnly: false, required: false, multiline: false, password: false, maxLength: null,
    editable: false, multiSelect: false, options: [], onValue: null, noToggleToOff: false })
  const fields = shallowRef([field('first', 'p1'), field('second', 'p2')])
  const revision = ref(0), pageId = ref('p1'), enabled = ref(true), active = ref(false)
  const patches: { id: string; value: PdfFormValue }[] = []
  let focusCount = 0
  let onWrite: (() => void) | undefined
  const pdf = { can: () => enabled.value, getId: () => 'pdf', getRevision: () => revision.value, getFormFields: () => fields.value,
    setFormFieldValue(id: string, value: PdfFormValue) {
      const callback = onWrite; onWrite = undefined; callback?.()
      patches.push({ id, value }); fields.value = fields.value.map(field => field.id === id ? { ...field, value } : field); revision.value++; return true
    } } as unknown as FPdf
  const studio = { currentUserId: 'author', isDisposed: false, getCommandDisabledReasons: () => [] } as unknown as OfficeStudio
  const scope = effectScope()
  let prepareInput: () => boolean = () => true
  const navigationLocked = ref(false)
  const form = scope.run(() => usePdfFormFill({ pdf: () => pdf, studio: () => studio, revision, pageId, enabled, active,
    permitted: () => enabled.value, visible: () => true, navigationLocked: () => navigationLocked.value, navigate: id => { if (!allowNavigation || !prepareInput()) return false; pageId.value = id; return true },
    focus: () => { focusCount++ }, stopOtherTools: () => {}, report: () => {} }))!
  prepareInput = form.commit
  form.toggle()
  function remote(id: string, text: string) {
    fields.value = fields.value.map(field => field.id === id ? { ...field, value: { kind: 'text', text } } : field)
    revision.value++
  }
  return { form, scope, fields, revision, pageId, enabled, patches, remote, navigationLocked, interceptWrite: (next: () => void) => { onWrite = next }, focusCount: () => focusCount }
}

describe('PDF form input ownership', () => {
  it('does not issue two native writes or release the widget during before-command reentry', () => {
    const h = fixture()
    try {
      h.form.change({ kind: 'text', text: 'once' })
      h.interceptWrite(() => {
        expect(h.form.commit()).toBe(false)
        h.form.releaseField()
        expect(h.form.navigate(1)).toBe(false)
        expect(h.form.reset(false)).toBe(false)
      })
      expect(h.form.commit()).toBe(true)
      expect(h.form.selected.value?.id).toBe('first')
      expect(h.patches).toEqual([{ id: 'first', value: { kind: 'text', text: 'once' } }])
    } finally { h.scope.stop() }
  })
  it('preserves input arriving during the previous write and denies navigation until it is saved', () => {
    const h = fixture()
    try {
      h.form.change({ kind: 'text', text: 'first version' })
      h.interceptWrite(() => { h.form.change({ kind: 'text', text: 'second version' }) })
      expect(h.form.navigate(1)).toBe(false)
      expect(h.pageId.value).toBe('p1')
      expect(h.form.draft.value).toEqual({ kind: 'text', text: 'second version' })
      expect(h.form.navigate(1)).toBe(true)
      expect(h.patches.map(p => p.value)).toEqual([{ kind: 'text', text: 'first version' }, { kind: 'text', text: 'second version' }])
    } finally { h.scope.stop() }
  })
  it('keeps local composition through an unrelated revision and commits once', async () => {
    const h = fixture()
    try {
      h.form.change({ kind: 'text', text: 'Local' }); h.form.composing.value = true
      h.remote('second', 'Remote'); await nextTick()
      expect(h.form.draft.value).toEqual({ kind: 'text', text: 'Local' })
      expect(h.form.composing.value).toBe(true)
      expect(h.form.commit()).toBe(false)
      h.form.change({ kind: 'text', text: '中文' }); h.form.composing.value = false; await nextTick()
      expect(h.form.commit()).toBe(true)
      expect(h.patches).toEqual([{ id: 'first', value: { kind: 'text', text: '中文' } }])
    } finally { h.scope.stop() }
  })
  it('retains a conflicting field draft and the final IME text until explicit cancellation', async () => {
    const h = fixture()
    try {
      h.form.composing.value = true
      h.remote('first', 'Remote'); await nextTick()
      h.form.change({ kind: 'text', text: '本地' }); h.form.composing.value = false; await nextTick()
      expect(h.form.draft.value).toEqual({ kind: 'text', text: '本地' })
      expect(h.form.commit()).toBe(false)
      expect(h.form.error.value).toContain('当前输入已保留')
      expect(h.patches).toHaveLength(0)
      h.form.cancelDraft()
      expect(h.form.draft.value).toEqual({ kind: 'text', text: 'Remote' })
      expect(h.form.error.value).toBe('')
    } finally { h.scope.stop() }
  })
  it('refreshes a clean field and commits before navigating to a different page', async () => {
    const h = fixture()
    try {
      h.remote('first', 'Remote'); await nextTick()
      expect(h.form.draft.value).toEqual({ kind: 'text', text: 'Remote' })
      h.form.change({ kind: 'text', text: 'Saved before Tab' })
      const beforeFocus = h.form.focusRequest.value
      h.form.navigate(1); await nextTick()
      expect(h.pageId.value).toBe('p2')
      expect(h.form.selected.value?.id).toBe('second')
      expect(h.form.focusRequest.value).toBe(beforeFocus + 1)
      expect(h.patches).toEqual([{ id: 'first', value: { kind: 'text', text: 'Saved before Tab' } }])
    } finally { h.scope.stop() }
  })
  it('keeps the active widget when the shared page command rejects Tab', () => {
    const h = fixture(false)
    try {
      h.form.change({ kind: 'text', text: 'Local' })
      expect(h.form.select('missing')).toBe(false)
      expect(h.form.pickOnCanvas('second')).toBe(false)
      expect(h.form.draft.value).toEqual({ kind: 'text', text: 'Local' })
      expect(h.patches).toHaveLength(0)
      expect(h.form.navigate(1)).toBe(false)
      expect(h.pageId.value).toBe('p1')
      expect(h.form.selected.value?.id).toBe('first')
      expect(h.patches).toHaveLength(0)
      expect(h.form.draft.value).toEqual({ kind: 'text', text: 'Local' })
    } finally { h.scope.stop() }
  })
  it('checks the declared target page and its navigation lock before touching local input', () => {
    const h = fixture()
    try {
      h.form.change({ kind: 'text', text: 'Pending' })
      h.navigationLocked.value = true
      expect(h.form.canNavigate(1)).toBe(false)
      expect(h.form.select('first', 'p2')).toBe(false)
      expect(h.form.select('second', 'p2')).toBe(false)
      expect(h.patches).toHaveLength(0)
      h.navigationLocked.value = false
      expect(h.form.navigate(1)).toBe(true)
      expect(h.patches).toHaveLength(1)
      expect(h.form.selected.value?.id).toBe('second')
    } finally { h.scope.stop() }
  })
  it('discards revoked drafts and invalidates focus scheduled before disposal', async () => {
    const h = fixture()
    h.form.change({ kind: 'text', text: 'Local' })
    h.enabled.value = false; await nextTick()
    expect(h.form.draft.value).toBeUndefined()
    expect(h.patches).toHaveLength(0)
    h.enabled.value = true; await nextTick(); h.form.toggle()
    h.form.stop(false)
    h.scope.stop(); await nextTick()
    expect(h.focusCount()).toBe(0)
  })
})
