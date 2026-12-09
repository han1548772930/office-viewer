import { expect, test } from 'vitest'
import { createBrowserPdfFormSubmissionService } from '../src/features/pdf/pdf-browser-form-submission.ts'
import { displayedPdfFormActions, normalizeNativePdfFormSubmission, preparePdfFormSubmission,
  type NativePdfFormAction, type NativePdfSubmissionField, type PdfFormSubmissionRequest } from '../src/features/pdf/pdf-form-submission.ts'
import type { PdfFormValue } from '../src/features/pdf/pdf-form-model.ts'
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
