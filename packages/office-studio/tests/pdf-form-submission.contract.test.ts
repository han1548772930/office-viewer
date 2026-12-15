import { expect, test } from 'vitest'
import { createBrowserPdfFormSubmissionService } from '../src/features/pdf/pdf-browser-form-submission.ts'
import { displayedPdfFormActions, hiddenPdfResetFields, nativePdfResetTargets, normalizeNativePdfFormSubmission, preparePdfFormSubmission,
  type NativePdfFormAction, type NativePdfSubmissionField, type PdfFormSubmissionRequest } from '../src/features/pdf/pdf-form-submission.ts'
import { applyPdfFormOverrides, type PdfFormValue } from '../src/features/pdf/pdf-form-model.ts'
import type { PdfPage } from '../src/features/pdf/pdf-page-plan.ts'

const action: NativePdfFormAction = {
  id: 'submit', sourceIndex: 0, rotation: 0, bounds: [.1, .2, .3, .4],
  label: 'Send', actionType: 'SubmitForm', event: 'activate', target: 'receive?flow=application', baseUrl: 'https://example.test/forms/',
  flags: 14, selectors: [{ kind: 'field', value: 'group' }], diagnostic: null,
}
const page: PdfPage = { id: 'page', sourceIndex: 0, width: 400, height: 600, rotation: 90 }
const field = (id: string, value: PdfFormValue, properties: Partial<NativePdfSubmissionField> = {}): NativePdfSubmissionField => ({
  fieldId: id, name: 'contact.' + id, label: id, required: false, noExport: false,
  value, sourceIndices: [0], ancestorIds: ['group'], buttonExports: [], selectedExportValue: null, ...properties,
})

test('SubmitForm validates required live fields after selection and uses current logical and export values', () => {
  const source = normalizeNativePdfFormSubmission({
    actions: [action], fields: [
      field('name', { kind: 'text', text: '' }, { required: true }),
      field('private', { kind: 'text', text: '' }, { required: true, noExport: true }),
      field('deleted', { kind: 'text', text: '' }, { required: true, sourceIndices: [1] }),
      field('groupOutside', { kind: 'text', text: '' }, { required: true, ancestorIds: [] }),
      field('region', { kind: 'button', name: 'North' }, { buttonExports: [
        { state: 'North', value: 'north-america', fdfName: null },
        { state: 'South', value: 'south-america', fdfName: null },
      ], selectedExportValue: 'north-america' }),
      field('option', { kind: 'choice', values: ['alpha', 'β'] }, { sourceIndices: [] }),
      field('note', { kind: 'text', text: '' }),
    ],
  }, 2)
  expect(displayedPdfFormActions(source, [page])[0]).toMatchObject({ pageId: 'page',
    target: 'https://example.test/forms/receive?flow=application', method: 'GET', format: 'urlEncoded' })
  expect(preparePdfFormSubmission(source, [page], 'submit')).toMatchObject({
    ok: false, issue: { code: 'missingRequired', fields: [{ fieldId: 'name' }] },
  })
  const edited: PdfPage = { ...page, formValues: [
    { fieldId: 'name', value: { kind: 'text', text: '张 三' } },
    { fieldId: 'region', value: { kind: 'button', name: 'South' } },
  ] }
  const result = preparePdfFormSubmission(source, [edited], 'submit')
  if (!result.ok) throw new Error(result.issue.message)
  expect(result.request.fields.map(entry => [entry.fieldId, entry.values])).toEqual([
    ['name', ['张 三']], ['region', ['south-america']], ['option', ['alpha', 'β']], ['note', []],
  ])
  expect(preparePdfFormSubmission(source, [edited], 'submit', { allowField: id => id !== 'option' })).toMatchObject({
    ok: false, issue: { code: 'unavailableField', fields: [{ fieldId: 'option' }] },
  })
  expect(preparePdfFormSubmission(source, [{ ...edited, sourceIndex: 1 }], 'submit')).toMatchObject({ issue: { code: 'missingAction' } })
})

test('native exclusion selects the other fields and distinguishes unsupported payloads and destinations', () => {
  const fields = [
    field('name', { kind: 'text', text: 'Alice' }),
    field('excluded', { kind: 'text', text: '' }, { required: true }),
  ]
  const submit = (changes: Partial<NativePdfFormAction>, extraFields = fields) =>
    preparePdfFormSubmission(normalizeNativePdfFormSubmission({ fields: extraFields, actions: [{ ...action, ...changes }] }, 1), [page], 'submit')
  const excluded = [{ kind: 'name', value: 'contact.excluded' }] as const
  expect(submit({ flags: 5, selectors: excluded })).toMatchObject({ ok: true, request: { fields: [{ fieldId: 'name' }] } })
  expect(submit({ target: 'javascript:alert(0)' })).toMatchObject({ issue: { code: 'invalidTarget' } })
  expect(submit({ target: 'https://user:secret@example.test/forms' })).toMatchObject({ issue: { code: 'invalidTarget' } })
  expect(submit({ flags: 256 })).toMatchObject({ issue: { code: 'missingRequired' } })
  expect(submit({ flags: 20 })).toMatchObject({ issue: { code: 'unsupportedFlags' } })
  expect(submit({ diagnostic: 'actionChain' })).toMatchObject({ issue: { code: 'actionChain' } })
  expect(submit({ flags: 5, selectors: excluded }, [
    field('path', { kind: 'text', text: '/private/file' }, { fileSelect: true }), ...fields,
  ])).toMatchObject({ issue: { code: 'fileSelect', fields: [{ fieldId: 'path' }] } })
})

test('whole-PDF submission ignores field selectors and other encoding flags and checks every retained field', () => {
  const source = normalizeNativePdfFormSubmission({ actions: [{ ...action, flags: 256 | 4 | 16 | 1024, selectors: [] }],
    fields: [field('name', { kind: 'text', text: 'Alice' }), field('private', { kind: 'text', text: 'Retained' }, { noExport: true })] }, 1)
  expect(preparePdfFormSubmission(source, [page], 'submit')).toMatchObject({ ok: true, request: { format: 'pdf', method: 'POST',
    fields: [{ fieldId: 'name' }, { fieldId: 'private' }] } })
  expect(preparePdfFormSubmission(source, [page], 'submit', { allowField: id => id !== 'private' })).toMatchObject({
    ok: false, issue: { code: 'unavailableField', fields: [{ fieldId: 'private' }] } })
  expect(preparePdfFormSubmission(source, [page], 'submit', { formats: ['fdf'] })).toMatchObject({ issue: { code: 'unsupportedFormat' } })
  expect(preparePdfFormSubmission({ ...source, actions: [{ ...source.actions[0]!, flags: 256 | 8 }] }, [page], 'submit'))
    .toMatchObject({ issue: { code: 'unsupportedFlags' } })
})

test('browser whole-PDF submission uses the native blob without text conversion and rejects missing bytes', async () => {
  const calls: RequestInit[] = []
  const service = createBrowserPdfFormSubmissionService(async (_target, init) => {
    calls.push(init!); return new Response(null, { status: 204 })
  })
  const pdf = new Blob(['%PDF-1.7\n'], { type: 'application/pdf' })
  const request: PdfFormSubmissionRequest = { actionId: 'submit', target: 'https://example.test/receive', format: 'pdf', method: 'POST', fields: [], pdf }
  await service.submit(request)
  expect(calls[0]?.body).toBe(pdf)
  expect(calls[0]?.headers).toEqual({ 'Content-Type': 'application/pdf' })
  await expect(service.submit({ ...request, pdf: undefined })).rejects.toThrow()
  await expect(service.submit({ ...request, method: 'GET' })).rejects.toThrow()
  expect(calls).toHaveLength(1)
})

test('browser SubmitForm sends each explicit URL, XFDF and FDF request once with the correct value encoding', async () => {
  const calls: { target: string; init?: RequestInit }[] = []
  let finish: ((response: Response) => void) | undefined
  const service = createBrowserPdfFormSubmissionService((target, init) => {
    calls.push({ target: String(target), init })
    if (calls.length === 1) return new Promise(resolve => { finish = resolve })
    return Promise.resolve(new Response(null, { status: 204 }))
  })
  const request: PdfFormSubmissionRequest = {
    actionId: 'send', target: 'https://example.test/forms?id=1', method: 'GET', format: 'urlEncoded',
    fields: [
      { fieldId: 'name', name: 'contact.name', label: 'Name', value: { kind: 'text', text: '张&三' }, values: ['张&三'] },
      { fieldId: 'choices', name: 'contact.options', label: 'Options', value: { kind: 'choice', values: ['1', '2'] }, values: ['1', '2'] },
      { fieldId: 'confirmed', name: 'accept', label: 'Accept', value: { kind: 'button', name: 'Yes' }, values: ['Yes'], fdfName: '#59#65#73' },
    ],
  }
  const first = service.submit(request, { unitId: 'unit' })
  await expect(service.submit(request, { unitId: 'unit' })).rejects.toThrow('已在提交')
  expect(calls.length).toBe(1)
  const url = new URL(calls[0]!.target)
  expect(url.searchParams.get('id')).toBe('1')
  expect(url.searchParams.get('contact.name')).toBe('张&三')
  expect(url.searchParams.getAll('contact.options')).toEqual(['1', '2'])
  expect(calls[0]!.init).toMatchObject({ method: 'GET', credentials: 'omit', redirect: 'error' })
  finish!(new Response(null, { status: 204 }))
  await expect(first).resolves.toEqual({ status: 204 })

  await service.submit({ ...request, method: 'POST', format: 'urlEncoded' }, { unitId: 'unit' })
  expect(String(calls[1]!.init?.body)).toContain('contact.name=%E5%BC%A0%26%E4%B8%89')
  await service.submit({ ...request, method: 'POST', format: 'xfdf' })
  expect(String(calls[2]!.init?.body)).toContain('<field name="contact"><field name="name"><value>张&amp;三</value></field>')
  await service.submit({ ...request, method: 'POST', format: 'fdf' })
  const fdf = String(calls[3]!.init?.body)
  expect(calls[3]!.init?.headers).toEqual({ 'Content-Type': 'application/vnd.fdf' })
  expect(fdf.startsWith('%FDF-1.2\n')).toBe(true)
  expect(fdf).toContain('/Kids [')
  expect(fdf).toContain('/V /#59#65#73')
  expect(fdf).toContain('/V <FEFF5f2000264e09>')
  expect(fdf.endsWith('%%EOF\n')).toBe(true)
})


test('mapping names change the serialized form key without changing selectors, permissions or diagnostics', async () => {
  const fields = [field('name', { kind: 'text', text: 'Alice' }, { mappingName: 'customer.姓名' })]
  const calls: string[] = []
  const service = createBrowserPdfFormSubmissionService(async (url, init) => {
    calls.push(init?.body ? String(init.body) : String(url))
    return new Response(null, { status: 204 })
  })
  for (const flags of [14, 32]) {
    const data = normalizeNativePdfFormSubmission({ fields, actions: [{ ...action, flags,
      selectors: [{ kind: 'name', value: 'contact.name' }] }] }, 1)
    expect(preparePdfFormSubmission(data, [page], 'submit', { allowField: () => false })).toMatchObject({
      ok: false, issue: { fields: [{ fieldId: 'name', name: 'contact.name' }] },
    })
    const result = preparePdfFormSubmission(data, [page], 'submit')
    if (!result.ok) throw new Error(result.issue.message)
    expect(result.request.fields).toMatchObject([{ fieldId: 'name', name: 'contact.name', mappingName: 'customer.姓名' }])
    await service.submit(result.request)
  }
  expect(new URL(calls[0]!).searchParams.get('customer.姓名')).toBe('Alice')
  expect(calls[1]).toContain('<field name="customer"><field name="姓名"><value>Alice</value>')
  expect(() => normalizeNativePdfFormSubmission({ fields: [{ ...fields[0], mappingName: '长'.repeat(342) }], actions: [action] }, 1)).toThrow()
})


test('native reset targets honor field groups, exclusion, NoExport and page removal without submitting', () => {
  const fields = [field('local', { kind: 'text', text: 'local' }, { noExport: true }),
    field('other', { kind: 'text', text: 'outside' }, { ancestorIds: [], name: 'outside' }),
    field('deleted', { kind: 'text', text: 'old' }, { sourceIndices: [1] })]
  const data = (params: Partial<NativePdfFormAction>) => normalizeNativePdfFormSubmission({ fields,
    actions: [{ ...action, actionType: 'ResetForm', flags: 0, target: null, ...params }] }, 2)
  const select = (params: Partial<NativePdfFormAction>) => nativePdfResetTargets(data(params), [page], 'submit')
  expect(select({})).toEqual(['local'])
  expect(select({ flags: 1 })).toEqual(['other'])
  expect(select({ flags: 1, selectors: null })).toEqual(['local', 'other'])
  expect(select({ selectors: [] })).toEqual([])
  expect(select({ selectors: [{ kind: 'name', value: 'contact' }] })).toEqual(['local'])
  expect(select({ resetSteps: [
    { flags: 1, selectors: [{ kind: 'name', value: 'contact' }] },
    { flags: 0, selectors: [{ kind: 'field', value: 'local' }] },
  ] })).toEqual(['local', 'other'])
  expect(() => data({ resetSteps: Array.from({ length: 65 }, () => ({ flags: 0 as const, selectors: null })) })).toThrow()
  expect(() => data({ actionType: 'SubmitForm', resetSteps: [{ flags: 0, selectors: null }] })).toThrow()
  const mixed = data({ actionType: 'SubmitForm', target: 'https://example.test/submit',
    resetSteps: [{ flags: 0, selectors: [{ kind: 'field', value: 'other' }] }] })
  expect(nativePdfResetTargets(mixed, [page], 'submit')).toBeNull()
  expect(nativePdfResetTargets(mixed, [page], 'submit', true)).toEqual(['other'])
  const next = data({ actionType: 'SubmitForm', target: 'https://example.test/submit', navigation: 'next',
    resetSteps: [{ flags: 0, selectors: [{ kind: 'field', value: 'other' }] }] })
  const second = { ...page, id: 'second', sourceIndex: 1 }
  expect(displayedPdfFormActions(next, [page, second])[0]).toMatchObject({
    navigation: 'next', navigationPageId: 'second', resetAfterSubmission: true,
  })
  expect(displayedPdfFormActions(next, [second, page])[0]?.navigationPageId).toBe(page.id)
  const fixed = data({ navigationSourceIndex: 1 })
  expect(displayedPdfFormActions(fixed, [second, page])[0]?.navigationPageId).toBe('second')
  expect(displayedPdfFormActions(fixed, [page])[0]?.navigationPageId).toBeUndefined()
  expect(() => data({ navigation: 'next', navigationSourceIndex: 1 })).toThrow()
  expect(() => data({ navigationSourceIndex: 2 })).toThrow()
  expect(displayedPdfFormActions(data({ navigation: 'previous' }), [second, page])[0]?.navigationPageId).toBe('second')
  expect(() => data({ navigation: 'last', resetSteps: Array.from({ length: 64 }, () => ({ flags: 0 as const, selectors: null })) })).toThrow()
  expect(() => normalizeNativePdfFormSubmission({ fields, actions: [{ ...action, navigation: 'Print' }] }, 2)).toThrow()
  expect(select({ event: 'pageOpen' })).toBeNull()
  expect(select({ flags: 2 })).toBeNull()
  expect(select({ diagnostic: 'actionChain' })).toBeNull()
  expect(preparePdfFormSubmission(data({}), [page], 'submit')).toMatchObject({ ok: false, issue: { code: 'unsupportedAction' } })
})


test('SubmitCoordinates uses the native button key, including suppressed prefix, and needs an explicit widget point', async () => {
  const sent: URLSearchParams[] = []
  const service = createBrowserPdfFormSubmissionService(async (url, init) => {
    sent.push(init?.body instanceof URLSearchParams ? init.body : new URL(String(url)).searchParams)
    return new Response(null, { status: 204 })
  })
  for (const [coordinateName, flags] of [['Apply', 20], ['', 28]] as const) {
    const data = normalizeNativePdfFormSubmission({ actions: [{ ...action, flags, coordinateName }], fields: [] }, 1)
    expect(displayedPdfFormActions(data, [page])[0]?.requiresCoordinates).toBe(true)
    expect(preparePdfFormSubmission(data, [page], 'submit')).toMatchObject({ issue: { code: 'missingCoordinates' } })
    expect(preparePdfFormSubmission(data, [page], 'submit', { widgetPoint: [NaN, 1] }).ok).toBe(false)
    const prepared = preparePdfFormSubmission(data, [page], 'submit', { widgetPoint: [0, 12] })
    if (!prepared.ok) throw new Error(prepared.issue.message)
    await service.submit(prepared.request)
  }
  expect(sent[0]!.get('Apply.x')).toBe('0')
  expect(sent[0]!.get('Apply.y')).toBe('12')
  expect(sent[1]!.get('x')).toBe('0')
  expect(sent[1]!.get('y')).toBe('12')
})


test('GET + SubmitPDF requires a capable host and never degrades to POST or an encoded URL', async () => {
  const source = normalizeNativePdfFormSubmission({ actions: [{ ...action, flags: 256 | 8 }],
    fields: [field('entry', { kind: 'text', text: 'value' })] }, 1)
  expect(displayedPdfFormActions(source, [page])[0]?.diagnostic).toBe('unsupportedFlags')
  expect(displayedPdfFormActions(source, [page], true)[0]).toMatchObject({ method: 'GET', format: 'pdf', diagnostic: null })
  expect(preparePdfFormSubmission(source, [page], 'submit', { supportsPdfGetBody: true, allowField: () => false }))
    .toMatchObject({ issue: { code: 'unavailableField' } })
  const prepared = preparePdfFormSubmission(source, [page], 'submit', { supportsPdfGetBody: true, formats: ['pdf'] })
  if (!prepared.ok) throw new Error(prepared.issue.message)
  expect(prepared.request).toMatchObject({ method: 'GET', format: 'pdf' })
  let calls = 0
  const browser = createBrowserPdfFormSubmissionService(async () => { calls++; return new Response(null) })
  await expect(browser.submit({ ...prepared.request, pdf: new Blob(['%PDF-'], { type: 'application/pdf' }) })).rejects.toThrow()
  expect(calls).toBe(0)
})


import { assertOfficePlatformService, OFFICE_PLATFORM_SERVICES } from '../src/api/office-platform-services.ts'

test('registered PDF submission formats and displayed actions share the same capability boundary', () => {
  const source = normalizeNativePdfFormSubmission({ actions: [{ ...action, flags: 256 }], fields: [] }, 1)
  const service = { formats: ['pdf'], submit: async () => ({}), supportsPdfGetBody: true }
  const register = (value: unknown) => assertOfficePlatformService(OFFICE_PLATFORM_SERVICES.pdfFormSubmission, value)
  expect(() => register(service)).not.toThrow()
  expect(() => register({ ...service, formats: ['xfdf'] })).toThrow()
  expect(() => register({ ...service, supportsPdfGetBody: 'yes' })).toThrow()
  expect(displayedPdfFormActions(source, [page], false, ['xfdf'])[0]?.diagnostic).toBe('unsupportedFormat')
  expect(displayedPdfFormActions(source, [page], false, ['pdf'])[0]?.diagnostic).toBeNull()
})

test('only a typed hidden reset is retained across unrelated edits and removed pages', () => {
  const hiddenResetValue = { kind: 'text' as const, text: 'initial' }
  const hidden = field('private', { kind: 'text', text: 'before' }, { hiddenResetValue, noExport: true })
  const actions = [{ ...action, actionType: 'ResetForm', target: null, flags: 0 }]
  const data = normalizeNativePdfFormSubmission({ fields: [hidden], actions }, 2)
  const targets = hiddenPdfResetFields(data, [page])
  const edit = { fieldId: 'private', reset: true, value: hiddenResetValue }
  const next = applyPdfFormOverrides([page], [], new Map([['private', edit]]), targets)
  expect(next[0]!.formValues).toEqual([edit])
  expect(applyPdfFormOverrides(next, [], new Map(), targets)[0]).toBe(next[0])
  expect(hiddenPdfResetFields(data, [{ ...page, sourceIndex: 1 }]).size).toBe(0)
  for (const invalid of [{ ...edit, reset: false }, { ...edit, value: hidden.value }]) {
    expect(() => applyPdfFormOverrides([page], [], new Map([['private', invalid]]), targets)).toThrow()
  }
  for (const patch of [{ fileSelect: true }, { sourceIndices: [] }, { hiddenResetValue: { kind: 'button', name: null } }]) {
    expect(() => normalizeNativePdfFormSubmission({ fields: [{ ...hidden, ...patch }], actions }, 2)).toThrow()
  }
  expect(() => normalizeNativePdfFormSubmission({ fields: [hidden], actions: [action] }, 2)).toThrow()
})


test('hidden radio reset requires at least one retained widget offering its default', () => {
  const actions = [{ ...action, actionType: 'ResetForm', target: null, flags: 0 }]
  const radio = field('region', { kind: 'button', name: 'North' }, { sourceIndices: [0, 1],
    hiddenResetValue: { kind: 'button', name: 'South' }, hiddenResetButtonPages: [1] })
  const data = normalizeNativePdfFormSubmission({ fields: [radio], actions }, 2)
  const second = { ...page, sourceIndex: 1, id: 'second' }
  expect(hiddenPdfResetFields(data, [page]).size).toBe(0)
  expect(hiddenPdfResetFields(data, [second, page]).has('region')).toBe(true)
  expect(hiddenPdfResetFields(data, [second]).has('region')).toBe(true)
  for (const hiddenResetButtonPages of [[], [2], [1, 1], [null], ['1']]) {
    expect(() => normalizeNativePdfFormSubmission({ fields: [{ ...radio, hiddenResetButtonPages }], actions }, 2)).toThrow()
  }
})
