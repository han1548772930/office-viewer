import { describe, expect, it } from 'vitest'
import { applyPdfFormOverrides, displayedPdfFormField, nativeFormFieldsById, nativePdfFormDesign, pdfFormOverrides, pdfFormTabOrder, validatePdfFieldValue } from '../src/features/pdf/pdf-form-model'
import type { NativePdfFormField, PdfFormValue } from '../src/features/pdf/pdf-form-model'
import type { PdfPage } from '../src/features/pdf/pdf-page-plan'
import { mapPdfRecording } from '../src/features/pdf/pdf-cross-recording'

const text: NativePdfFormField = {
  id: 'widget-1-0', fieldId: 'field-2-0', designId: null, sourceIndex: 0, ordinal: 0, rotation: 0,
  bounds: [0.125, 0.25, 0.5, 0.5], kind: 'text', name: 'customer', label: 'Customer',
  value: { kind: 'text', text: 'Old' }, defaultValue: { kind: 'text', text: 'Default' },
  readOnly: false, required: true, multiline: false, password: false, maxLength: 10,
  editable: false, multiSelect: false, noToggleToOff: false, options: [], onValue: null,
}
const pages: PdfPage[] = [
  { id: 'first', sourceIndex: 0, width: 200, height: 400, rotation: 0 },
  { id: 'second', sourceIndex: 1, width: 200, height: 400, rotation: 90 },
]
const second: NativePdfFormField = { ...text, id: 'widget-3-0', sourceIndex: 1 }

const tabPositions = [
  { id: 'bottom-left', bounds: [.15, .66, .4, .77] }, { id: 'top-right', bounds: [.6, .2, .9, .35] },
  { id: 'bottom-right', bounds: [.58, .61, .86, .71] }, { id: 'top-left', bounds: [.1, .22, .35, .3] },
] as const

describe('native PDF form model', () => {
  it('checks mapped fields and evolving radio state before a cross-document sequence starts', () => {
    const widget = displayedPdfFormField(text, pages[0]!)
    const take = { token: {}, images: new Map(), pages: [], fields: ['from'], steps: [
      { id: 'pdf.command.set-form-field-value', params: { fieldId: 'from', value: { kind: 'button', name: 'A' } } },
      { id: 'pdf.command.set-form-field-value', params: { fieldId: 'from', value: { kind: 'button', name: null } } },
    ] } as const
    const mapping = { pages: {}, fields: { from: text.fieldId } }
    const radio = { ...widget, kind: 'radio', onValue: 'A', value: { kind: 'button', name: null }, defaultValue: null } as const
    const replay = (group: typeof widget[]) => mapPdfRecording(take, mapping, pages, group, () => 'unused')
    expect(() => replay([widget])).toThrow()
    expect(() => replay([{ ...radio, noToggleToOff: true }])).toThrow()
    expect(() => replay([radio, { ...radio, id: 'other', noExport: true }])).toThrow()
    expect(replay([radio]).steps[1]?.params).toMatchObject({ fieldId: text.fieldId, value: { name: null } })
    expect(take.steps[0].params.fieldId).toBe('from')
  })
  it('validates only surviving radio widgets after a recorded page deletion', () => {
    const group = pages.map((page, index) => ({
      ...displayedPdfFormField(index ? second : text, page), kind: 'radio' as const,
      onValue: index ? 'B' : 'A', value: { kind: 'button' as const, name: null }, defaultValue: null,
    }))
    const replay = (name: string) => mapPdfRecording({
      token: {}, images: new Map(), pages: ['old'], fields: ['from'], steps: [
        { id: 'pdf.command.change-pages', params: { change: { type: 'delete', pageId: 'old' } } },
        { id: 'pdf.command.set-form-field-value', params: { fieldId: 'from', value: { kind: 'button', name } } },
      ],
    }, { pages: { old: 'first' }, fields: { from: text.fieldId } }, pages, group, () => 'unused')
    expect(() => replay('A')).toThrow(/button state/)
    expect(replay('B').steps[1]?.params).toMatchObject({ fieldId: text.fieldId, value: { name: 'B' } })
    expect(pages.map(page => page.id)).toEqual(['first', 'second'])
  })
  it.each([
    ['row', ['top-left', 'top-right', 'bottom-left', 'bottom-right']],
    ['row-right-to-left', ['top-right', 'top-left', 'bottom-right', 'bottom-left']],
    ['column', ['top-left', 'bottom-left', 'top-right', 'bottom-right']],
    ['column-right-to-left', ['top-right', 'bottom-right', 'top-left', 'bottom-left']],
  ] as const)('follows spatial %s traversal without modifying paint order', (tabOrder, expected) => {
    const fields = tabPositions.map((position, ordinal) => displayedPdfFormField({ ...text, ...position, ordinal, tabOrder }, pages[0]!))
    const later = displayedPdfFormField(second, pages[1]!)
    expect(pdfFormTabOrder([...fields, later]).map(field => field.id)).toEqual([...expected, later.id])
    expect(fields.map(field => field.id)).toEqual(tabPositions.map(position => position.id))
  })

  it('orders columns by their displayed rectangle after a pending page rotation', () => {
    const rotated = { ...pages[0]!, rotation: 90 } as const
    const fields = tabPositions.map((position, ordinal) => displayedPdfFormField({
      ...text, ...position, ordinal, tabOrder: 'column-right-to-left',
    }, rotated))
    expect(pdfFormTabOrder(fields).map(field => field.id)).toEqual(['top-left', 'top-right', 'bottom-left', 'bottom-right'])
  })

  it('retains a shared form change on both widget pages and rotates visible geometry', () => {
    const value: PdfFormValue = { kind: 'text', text: 'Updated' }
    const changed = applyPdfFormOverrides(pages, [text, second], new Map([[text.fieldId, { fieldId: text.fieldId, value }]]))
    expect(changed[0]?.formValues).toEqual(changed[1]?.formValues)
    expect(pdfFormOverrides([changed[1]!]).get(text.fieldId)?.value).toEqual(value)
    expect(displayedPdfFormField(second, pages[1]!, value)).toMatchObject({ pageId: 'second',
      bounds: [0.5, 0.125, 0.75, 0.5], rotation: 90, value })
    const reset = applyPdfFormOverrides(changed, [text, second], new Map([[text.fieldId, { fieldId: text.fieldId, value: text.value }]]))
    expect(pdfFormOverrides(reset).size).toBe(0)
  })

  it('validates Unicode characters instead of UTF-16 units in limits and authored defaults', () => {
    const field = { ...text, maxLength: 1 }, value = { kind: 'text', text: '𠮷' } as const
    expect(validatePdfFieldValue([field], value)).toEqual(value)
    for (const invalid of ['𠮷A', '\uD800', '\u0085']) {
      expect(() => validatePdfFieldValue([field], { kind: 'text', text: invalid })).toThrow()
    }
    const spec = { id: 'name', name: 'Name', kind: 'text', maxLength: 1, defaultValue: value,
      widgets: [{ pageId: 'first', bounds: [.1, .1, .5, .2] }] } as const
    expect(nativePdfFormDesign({ fields: [spec] }, pages).fields[0]?.defaultValue).toEqual(value)
    expect(() => nativePdfFormDesign({ fields: [{ ...spec, password: true }] }, pages)).toThrow()
    const password = { ...spec, password: true, defaultValue: undefined }
    expect(nativePdfFormDesign({ fields: [password] }, pages).fields[0]?.password).toBe(true)
    expect(() => nativePdfFormDesign({ fields: [{ ...password, comb: true }] }, pages)).toThrow()
    expect(() => nativePdfFormDesign({ fields: [{ ...spec, commitOnSelection: true }] }, pages)).toThrow()
    const list = { id: 'list', kind: 'list', name: 'List', widgets: spec.widgets, options: [{ value: '1', label: 'One' }], commitOnSelection: true } as const
    expect(nativePdfFormDesign({ fields: [list] }, pages).fields[0]?.commitOnSelection).toBe(true)
    expect(nativePdfFormDesign({ fields: [{ ...list, sortOptions: true }] }, pages).fields[0]?.sortOptions).toBe(true)
    expect(() => nativePdfFormDesign({ fields: [{ ...spec, sortOptions: true }] }, pages)).toThrow()
    expect(() => nativePdfFormDesign({ fields: [{ ...list, sortOptions: 1 as unknown as boolean }] }, pages)).toThrow()
    expect(nativePdfFormDesign({ fields: [{ ...list, topIndex: 0 }] }, pages).fields[0]?.topIndex).toBe(0)
    for (const topIndex of [-1, 0.5, 1, NaN]) {
      expect(() => nativePdfFormDesign({ fields: [{ ...list, topIndex }] }, pages)).toThrow()
    }
    expect(() => nativePdfFormDesign({ fields: [{ ...list, kind: 'dropdown', topIndex: 0 }] }, pages)).toThrow()
    expect(() => nativePdfFormDesign({ fields: [{ ...spec, defaultValue: { kind: 'text', text: '𠮷A' } }] }, pages)).toThrow()
  })

  it('keeps explicit zero widget rotation distinct from the placement basis and inherited alignment', () => {
    const widget = { pageId: 'first', bounds: [.1, .2, .5, .8] as const }
    const spec = { id: 'address', name: 'Address', kind: 'text' as const, widgets: [widget] }
    const rotated = pages.map(page => ({ ...page, rotation: 90 as const }))
    const field = nativePdfFormDesign({ fields: [{ ...spec, widgets: [{ ...widget, widgetRotation: 0 }], quadding: 0 }] }, rotated).fields[0]!
    expect(field.quadding).toBe(0)
    expect(field.widgets[0]).toMatchObject({ basisRotation: 90, widgetRotation: 0, bounds: widget.bounds })
    const inherited = nativePdfFormDesign({ fields: [spec] }, rotated).fields[0]!
    expect(inherited).not.toHaveProperty('quadding')
    expect(inherited.widgets[0]).not.toHaveProperty('widgetRotation')
    expect(() => nativePdfFormDesign({ fields: [{ ...spec, kind: 'checkbox', quadding: 1 }] }, rotated)).toThrow()
    expect(() => nativePdfFormDesign({ fields: [{ ...spec, widgets: [{ ...widget, widgetRotation: 45 as 90 }] }] }, rotated)).toThrow()
  })

  it('copies design geometry and options and rejects combinations the native writer cannot preserve', () => {
    const bounds: [number, number, number, number] = [.1, .2, .5, .8]
    const options = [{ label: 'One', value: '1' }]
    const spec = { id: 'pick', name: 'Pick', kind: 'dropdown' as const, options, widgets: [{ pageId: 'first', bounds }] }
    const dto = nativePdfFormDesign({ fields: [spec] }, pages)
    bounds[0] = .3; options[0]!.value = '2'
    expect(dto.fields[0]!.options?.[0]?.value).toBe('1')
    expect(dto.fields[0]!.widgets[0]!.bounds[0]).toBe(.1)
    for (const invalid of [{ ...spec, id: '甲'.repeat(86) }, { ...spec, name: 'A.B' }, { ...spec, multiline: true },
      { ...spec, multiSelect: true }, { ...spec, options: [...options, ...options] }, { ...spec, label: 'a\tb' },
      { ...spec, defaultValue: { kind: 'choice' as const, values: ['missing'] } }]) {
      expect(() => nativePdfFormDesign({ fields: [invalid] }, pages)).toThrow()
    }
  })

  it('requires an editable retained widget rather than the first widget in paint order', () => {
    const value = { kind: 'text', text: 'edited' } as const
    const widgets = [{ ...text, readOnly: true }, second]
    expect(validatePdfFieldValue(widgets, value)).toEqual(value)
    const retained = nativeFormFieldsById(widgets, new Set([0]))
    expect(() => validatePdfFieldValue(retained.get(text.fieldId)!, value)).toThrow()
  })

  it('checks native text constraints and preserves radio selection semantics', () => {
    expect(() => validatePdfFieldValue([text], { kind: 'text', text: 'x'.repeat(11) })).toThrow()
    expect(() => validatePdfFieldValue([text], { kind: 'text', text: 'x\ny' })).toThrow()
    const radio: NativePdfFormField = { ...text, kind: 'radio', value: { kind: 'button', name: 'A' },
      defaultValue: null, onValue: 'A', noToggleToOff: true }
    expect(() => validatePdfFieldValue([radio], { kind: 'button', name: null })).toThrow()
    const off = { kind: 'button', name: null } as const
    const unselected = { ...radio, value: off }
    expect(validatePdfFieldValue([unselected], off)).toEqual(off)
    // An unsaved local selection changes the transition even when native /V is Off.
    expect(() => validatePdfFieldValue([unselected], off, false, radio.value)).toThrow()
    expect(validatePdfFieldValue([radio], off, false, off)).toEqual(off)
    expect(validatePdfFieldValue([radio], { kind: 'button', name: null }, true)).toEqual({ kind: 'button', name: null })
  })

  it('designs comb fields with a finite character limit and preserves native empty choice exports', () => {
    const field = { id: 'code', name: 'Code', kind: 'text', comb: true, widgets: [{ pageId: 'first', bounds: [.1, .1, .5, .2] }] } as const
    expect(nativePdfFormDesign({ fields: [{ ...field, maxLength: 8 }] }, pages).fields[0]).toMatchObject({ comb: true, maxLength: 8 })
    expect(() => nativePdfFormDesign({ fields: [field] }, pages)).toThrow()
    expect(() => nativePdfFormDesign({ fields: [{ ...field, maxLength: 8, multiline: true }] }, pages)).toThrow()
    const choice: NativePdfFormField = { ...text, kind: 'dropdown', options: [{ value: '', label: '未指定' }] }
    expect(validatePdfFieldValue([choice], { kind: 'choice', values: [''] })).toEqual({ kind: 'choice', values: [''] })
  })
})


describe('AcroForm field-specific flags', () => {
  const shared = { id: 'delivery', name: 'Delivery', widgets: pages.map(page => ({ pageId: page.id, bounds: [.1, .2, .3, .4] as const })) }
  it('keeps repeated on states only when the radio group explicitly links them', () => {
    const radio = { ...shared, kind: 'radio' as const, widgets: shared.widgets.map(widget => ({ ...widget, onValue: 'North' })) }
    expect(() => nativePdfFormDesign({ fields: [radio] }, pages)).toThrow()
    const linked = nativePdfFormDesign({ fields: [{ ...radio, radiosInUnison: true }] }, pages).fields[0]!
    expect(linked.radiosInUnison).toBe(true)
    expect(linked.widgets.map(widget => widget.onValue)).toEqual(['North', 'North'])
    expect(() => nativePdfFormDesign({ fields: [{ ...radio, radiosInUnison: true, doNotSpellCheck: true }] }, pages)).toThrow()
  })
  it('only disables spell checking for text and editable choice controls', () => {
    const combo = { ...shared, kind: 'dropdown' as const, doNotSpellCheck: true, options: [{ value: 'v', label: 'Value' }] }
    expect(() => nativePdfFormDesign({ fields: [combo] }, pages)).toThrow()
    expect(nativePdfFormDesign({ fields: [{ ...combo, editable: true }] }, pages).fields[0]?.doNotSpellCheck).toBe(true)
    expect(nativePdfFormDesign({ fields: [{ ...shared, kind: 'text', doNotScroll: true }] }, pages).fields[0]?.doNotScroll).toBe(true)
    expect(() => nativePdfFormDesign({ fields: [{ ...combo, editable: true, doNotScroll: true }] }, pages)).toThrow()
    expect(() => nativePdfFormDesign({ fields: [{ ...shared, kind: 'text', radiosInUnison: true }] }, pages)).toThrow()
  })
  it('keeps button export text distinct from the appearance and rejects ambiguous links', () => {
    const widgets = shared.widgets.map((widget, i) => ({ ...widget, onValue: String(i), exportValue: i ? '南区' : '北区' }))
    const field = { ...shared, kind: 'radio' as const, widgets, defaultValue: { kind: 'button' as const, name: '1' } }
    const native = nativePdfFormDesign({ fields: [field] }, pages).fields[0]!
    expect(native.widgets.map(item => item.exportValue)).toEqual(['北区', '南区'])
    expect(native.defaultValue).toEqual({ kind: 'button', name: '1' })
    const linked = widgets.map(widget => ({ ...widget, onValue: '1' }))
    expect(() => nativePdfFormDesign({ fields: [{ ...field, widgets: linked, radiosInUnison: true }] }, pages)).toThrow(/Conflicting/)
    expect(() => nativePdfFormDesign({ fields: [{ ...shared, kind: 'text', widgets: [{ ...shared.widgets[0]!, exportValue: 'x' }] }] }, pages)).toThrow()
  })
})
