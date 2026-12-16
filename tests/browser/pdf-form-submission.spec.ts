import { readFile } from 'node:fs/promises'
import { expect, test } from '@playwright/test'
import { evaluateWorkbench } from './helpers/workbench-runtime'

function submissionFixture(flags = 12, readOnly = false, variant?: 'mapped' | 'reset' | 'resetChain' | 'hiddenReset' | 'password'): Buffer {
  const art = 'BT /F1 12 Tf 30 260 Td (Native AcroForm submission) Tj ET'
  const objects = [
    '<< /Type /Catalog /Pages 2 0 R /AcroForm 4 0 R /URI << /Base (https://forms.example.test/) >> >>',
    '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
    '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 300 320] /Contents 5 0 R /Annots [6 0 R 7 0 R 8 0 R] /Resources << /Font << /F1 9 0 R >> >> >>',
    '<< /Fields [6 0 R 7 0 R 8 0 R] /DA (/F1 12 Tf 0 g) /DR << /Font << /F1 9 0 R >> >> >>',
    `<< /Length ${art.length} >>\nstream\n${art}\nendstream`,
    `<< /Subtype /Widget /FT /Tx /P 3 0 R /T (Name) /Ff ${readOnly ? 3 : 2} /Rect [30 195 205 220] /V (${readOnly ? 'Preset' : ''}) >>`,
    '<< /Subtype /Widget /FT /Tx /P 3 0 R /T (Private) /F 2 /Ff 4 /Rect [30 155 205 180] /V (keep local) >>',
    '<< /Subtype /Widget /FT /Btn /P 3 0 R /T (Send) /Ff 65536 /Rect [30 100 120 130] /MK << /CA (Send application) >> /A 10 0 R >>',
    '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>',
    `<< /S /SubmitForm /F << /Type /Filespec /FS /URL /F (receive?form=application) >> /Fields [6 0 R 7 0 R] /Flags ${flags} >>`,
  ]
  if (variant) {
    objects[5] = objects[5]!.replace('/T (Name)', '/T (Name) /TM (customer.name) /DV (Initial)')
    objects[7] = objects[7]!.replace('/T (Send)', '/T (Send) /TM (Apply)')
    if (variant === 'hiddenReset') {
      objects[6] = objects[6]!.replace('/Ff 4', '/Ff 4 /DV (Hidden default)')
      objects[9] = '<< /S /ResetForm /Fields [(Private)] >>'
    }
    if (variant === 'password') objects[5] = objects[5]!.replace('/Ff 2 ', '/Ff 8192 ')
    if (variant === 'reset' || variant === 'resetChain') {
      objects[7] = objects[7]!.replace('(Send application)', '(Restore name)')
      objects[9] = variant === 'resetChain'
        ? '<< /S /ResetForm /Fields [6 0 R] /Next [<< /S /ResetForm /Fields [(Private)] >> << /S /ResetForm /Fields [6 0 R] >>] >>'
        : '<< /S /ResetForm /Fields [6 0 R] >>'
      objects[6] = objects[6]!.replace('/F 2 /Ff 4', '/Ff 4 /DV (Private default)')
    }
  }
  let pdf = '%PDF-1.7\n'
  const xref = ['0000000000 65535 f \n']
  for (const [index, body] of objects.entries()) {
    xref.push(String(pdf.length).padStart(10, '0') + ' 00000 n \n')
    pdf += `${index + 1} 0 obj\n${body}\nendobj\n`
  }
  const start = pdf.length
  pdf += `xref\n0 ${xref.length}\n${xref.join('')}trailer\n<< /Size ${xref.length} /Root 1 0 R >>\nstartxref\n${start}\n%%EOF\n`
  return Buffer.from(pdf, 'latin1')
}

test('a native PDF button submits current required fields after explicit activation and survives saving', async ({ page }) => {
  const requests: string[] = []
  await page.route('https://forms.example.test/receive**', async route => {
    requests.push(route.request().url())
    await route.fulfill({ status: 204, headers: { 'Access-Control-Allow-Origin': '*' } })
  })
  await page.goto('/')
  await page.locator('.file-picker-host input[type=file]').setInputFiles({
    name: 'Submit.pdf', mimeType: 'application/pdf', buffer: submissionFixture(),
  })
  const workbench = page.locator('.pdf-workbench')
  const viewport = workbench.locator('.pdf-viewport')
  await expect(viewport.locator('[data-pdf-current-page="true"] .pdf-page-canvas')).toHaveAttribute('aria-busy', 'false')
  expect(requests).toHaveLength(0)

  await workbench.getByRole('tab', { name: '插入', exact: true }).click()
  await workbench.getByRole('button', { name: '表单工具', exact: true }).click()
  await workbench.getByRole('button', { name: '开始填写', exact: true }).click()
  const name = viewport.getByRole('textbox', { name: 'Name' })
  const send = viewport.getByRole('button', { name: '向 forms.example.test 提交表单' })
  await expect(name).toHaveAttribute('aria-required', 'true')
  await expect(send).toBeVisible()
  expect(requests).toHaveLength(0)
  await send.click()
  await expect(workbench.getByText('请填写要求提交的必填字段。', { exact: false })).toBeVisible()
  expect(requests).toHaveLength(0)

  await name.fill('Alice & Bob')
  await send.click()
  await expect(workbench.getByText('表单已提交', { exact: true })).toBeVisible()
  expect(requests).toHaveLength(1)
  const request = new URL(requests[0]!)
  expect(request.searchParams.get('form')).toBe('application')
  expect(request.searchParams.get('Name')).toBe('Alice & Bob')
  expect(request.searchParams.has('Private')).toBe(false)

  const download = page.waitForEvent('download')
  await viewport.press('ControlOrMeta+s')
  const path = await (await download).path()
  if (!path) throw new Error('Missing filled PDF download')
  const bytes = await readFile(path)
  const reopened = await evaluateWorkbench(page, async ({ officeAPI }, input) => {
    const pdf = await officeAPI.openPdf(new File([new Uint8Array(input)], 'Reopened.pdf', { type: 'application/pdf' }), { makeCurrent: false })
    try { return { actions: pdf.getFormActions(), fields: pdf.getFormFields() } }
    finally { officeAPI.closePdf(pdf.getId()) }
  }, Array.from(bytes))
  expect(reopened.actions).toMatchObject([{ label: 'Send application', target: 'https://forms.example.test/receive?form=application',
    method: 'GET', format: 'urlEncoded', diagnostic: null }])
  expect(reopened.fields).toContainEqual(expect.objectContaining({ name: 'Name', required: true, value: { kind: 'text', text: 'Alice & Bob' } }))
  expect(requests).toHaveLength(1)
})

test('a prefilled read-only form can enter fill mode and activate its native submit button', async ({ page }) => {
  const requests: string[] = []
  await page.route('https://forms.example.test/receive**', async route => {
    requests.push(route.request().url())
    await route.fulfill({ status: 204, headers: { 'Access-Control-Allow-Origin': '*' } })
  })
  await page.goto('/')
  await page.locator('.file-picker-host input[type=file]').setInputFiles({ name: 'Preset.pdf', mimeType: 'application/pdf', buffer: submissionFixture(12, true) })
  const workbench = page.locator('.pdf-workbench'), viewport = workbench.locator('.pdf-viewport')
  await workbench.getByRole('tab', { name: '插入', exact: true }).click()
  await workbench.getByRole('button', { name: '表单工具', exact: true }).click()
  await workbench.getByRole('button', { name: '开始填写', exact: true }).click()
  await expect(workbench.getByRole('button', { name: '清空表单', exact: true })).toBeDisabled()
  await expect(workbench.getByRole('button', { name: '下一个字段', exact: true })).toBeDisabled()
  expect(requests).toHaveLength(0)
  const submit = viewport.getByRole('button', { name: '向 forms.example.test 提交表单' })
  await viewport.focus()
  await viewport.press('Tab')
  await expect(submit).toBeFocused()
  await submit.press('Enter')
  await expect(workbench.getByText('表单已提交', { exact: true })).toBeVisible()
  expect(requests).toHaveLength(1)
  expect(new URL(requests[0]!).searchParams.get('Name')).toBe('Preset')
  await workbench.getByRole('button', { name: '结束填写', exact: true }).click()
  await expect(viewport.locator('.pdf-form-submit-widget')).toHaveCount(0)
})

test('whole-PDF SubmitForm posts the native edited file once and respects export denial', async ({ page }) => {
  const bodies: Buffer[] = [], types: string[] = [], methods: string[] = []
  await page.route('https://forms.example.test/receive**', async route => {
    const request = route.request()
    if (request.method() === 'OPTIONS') {
      await route.fulfill({ status: 204, headers: { 'Access-Control-Allow-Origin': '*', 'Access-Control-Allow-Methods': 'POST', 'Access-Control-Allow-Headers': 'content-type' } })
      return
    }
    bodies.push(request.postDataBuffer()!)
    types.push(request.headers()['content-type']!)
    methods.push(request.method())
    await route.fulfill({ status: 204, headers: { 'Access-Control-Allow-Origin': '*' } })
  })
  await page.goto('/')
  await page.locator('.file-picker-host input[type=file]').setInputFiles({ name: 'Submit-PDF.pdf', mimeType: 'application/pdf', buffer: submissionFixture(256) })
  const workbench = page.locator('.pdf-workbench'), viewport = workbench.locator('.pdf-viewport')
  await expect(viewport.locator('[data-pdf-current-page="true"] .pdf-page-canvas')).toHaveAttribute('aria-busy', 'false')
  await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!
    studio.executeCommandSync('pdf.ui.fill-forms', { unitId: pdf.getId() })
    const guard = officeAPI.registerPdfPermissionProvider(pdf.getId(), ({ action }) => action !== 'export')
    Object.assign(window, { releaseSubmitPdfGuard: () => guard.dispose() })
  })
  const name = viewport.getByRole('textbox', { name: 'Name', exact: true })
  const send = viewport.getByRole('button', { name: '向 forms.example.test 提交完整 PDF' })
  await name.fill('Current native value')
  await expect(send).toBeDisabled()
  expect(await evaluateWorkbench(page, async ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    return pdf.submitFormAsync(pdf.getFormActions()[0]!.id).then(() => false, () => true)
  })).toBe(true)
  expect(bodies).toHaveLength(0)
  await page.evaluate(() => (window as Window & { releaseSubmitPdfGuard(): void }).releaseSubmitPdfGuard())
  await send.click()
  await expect(workbench.getByText('表单已提交', { exact: true })).toBeVisible()
  expect(methods).toEqual(['POST'])
  expect(types).toEqual(['application/pdf'])
  expect(bodies[0]!.subarray(0, 5).toString('ascii')).toBe('%PDF-')
  const fields = await evaluateWorkbench(page, async ({ officeAPI }, bytes) => {
    const pdf = await officeAPI.openPdf(new File([new Uint8Array(bytes)], 'Submitted.pdf', { type: 'application/pdf' }), { makeCurrent: false })
    try { return pdf.getFormFields() } finally { officeAPI.closePdf(pdf.getId()) }
  }, Array.from(bodies[0]!))
  expect(fields).toContainEqual(expect.objectContaining({ name: 'Name', value: { kind: 'text', text: 'Current native value' } }))
})


for (const variant of ['mapped', 'reset', 'resetChain'] as const) {
  test(`native PDF ${variant} action respects field identity, user activation and native saving`, async ({ page }) => {
    const requests: string[] = []
    await page.route('https://forms.example.test/**', async route => {
      requests.push(route.request().url())
      await route.fulfill({ status: 204, headers: { 'Access-Control-Allow-Origin': '*' } })
    })
    await page.goto('/')
    await page.locator('.file-picker-host input[type=file]').setInputFiles({
      name: `${variant}.pdf`, mimeType: 'application/pdf', buffer: submissionFixture(28, false, variant),
    })
    const bench = page.locator('.pdf-workbench'), viewport = bench.locator('.pdf-viewport')
    await expect(viewport.locator('[data-pdf-current-page="true"] .pdf-page-canvas')).toHaveAttribute('aria-busy', 'false')
    await bench.getByRole('tab', { name: '插入', exact: true }).click()
    await bench.getByRole('button', { name: '表单工具', exact: true }).click()
    await bench.getByRole('button', { name: '开始填写', exact: true }).click()
    const input = viewport.getByRole('textbox', { name: 'Name', exact: true })
    await input.fill('A & B')
    if (variant === 'mapped') {
      const button = viewport.getByRole('button', { name: '向 forms.example.test 提交表单' })
      await button.press('Enter')
      await expect(bench.getByText('请在页面上点击原生提交按钮以提供位置。', { exact: false })).toBeVisible()
      expect(requests).toHaveLength(0)
      await button.click({ position: { x: 12, y: 8 } })
      await expect(bench.getByText('表单已提交', { exact: true })).toBeVisible()
      const query = new URL(requests[0]!).searchParams
      expect(query.get('customer.name')).toBe('A & B')
      expect(query.has('Name')).toBe(false)
      expect(query.has('Private')).toBe(false)
      expect(Math.abs(Number(query.get('Apply.x')) - 12)).toBeLessThanOrEqual(1)
      expect(Math.abs(Number(query.get('Apply.y')) - 8)).toBeLessThanOrEqual(1)
    } else {
      // Only the active field mounts an editor. Read the other widget through
      // the model without changing focus or committing another input.
      const local = () => evaluateWorkbench(page, ({ officeAPI }) =>
        officeAPI.getActivePdf()!.getFormFields().find(field => field.name === 'Private')?.value)
      await viewport.getByRole('button', { name: 'Restore name' }).click()
      await expect(input).toHaveValue('Initial')
      const expected = { kind: 'text', text: variant === 'resetChain' ? 'Private default' : 'keep local' }
      await expect.poll(local).toEqual(expected)
      expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.undo())).toBe(true)
      await expect(input).toHaveValue('A & B')
      await expect.poll(local).toEqual({ kind: 'text', text: 'keep local' })
      expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.redo())).toBe(true)
      await expect(input).toHaveValue('Initial')
      await expect.poll(local).toEqual(expected)
      await input.press('Tab')
      const privateField = viewport.getByRole('textbox', { name: 'Private', exact: true })
      await expect(privateField).toBeFocused()
      await expect(privateField).toHaveValue(expected.text)
    }
    const downloading = page.waitForEvent('download')
    await viewport.press('ControlOrMeta+s')
    const path = await (await downloading).path()
    if (!path) throw new Error('Expected saved AcroForm')
    const reopened = await evaluateWorkbench(page, async ({ officeAPI }, data) => {
      const copy = await officeAPI.openPdf(new File([new Uint8Array(data)], 'saved.pdf', { type: 'application/pdf' }), { makeCurrent: false })
      try { return { fields: copy.getFormFields(), actions: copy.getFormActions() } }
      finally { officeAPI.closePdf(copy.getId()) }
    }, Array.from(await readFile(path)))
    expect(reopened.fields.find(field => field.name === 'Name')).toMatchObject({ mappingName: 'customer.name',
      value: { kind: 'text', text: variant !== 'mapped' ? 'Initial' : 'A & B' } })
    if (variant !== 'mapped') {
      expect(reopened.fields.find(field => field.name === 'Private')).toMatchObject({ noExport: true, value: { text: variant === 'resetChain' ? 'Private default' : 'keep local' } })
      expect(reopened.actions).toMatchObject([{ actionType: 'ResetForm', diagnostic: null }])
    } else expect(reopened.actions).toMatchObject([{ actionType: 'SubmitForm', requiresCoordinates: true }])
    expect(requests).toHaveLength(variant !== 'mapped' ? 0 : 1)
  })
}


for (const variant of ['password', 'reset'] as const) {
  test(`editing a ${variant === 'password' ? 'password' : 'non-exportable'} PDF value discards the active recording`, async ({ page }) => {
    await page.goto('/')
    await page.locator('.file-picker-host input[type=file]').setInputFiles({
      name: 'Private.pdf', mimeType: 'application/pdf', buffer: submissionFixture(12, false, variant),
    })
    await expect(page.locator('.pdf-workbench [data-pdf-current-page="true"] .pdf-page-canvas')).toHaveAttribute('aria-busy', 'false')
    const result = await evaluateWorkbench(page, ({ officeAPI }, name) => {
      const pdf = officeAPI.getActivePdf()!, field = pdf.getFormFields().find(entry => entry.name === name)!
      const started = pdf.startRecording(), edited = pdf.setFormFieldValue(field.fieldId, { kind: 'text', text: 'private edit' })
      let rejected = false
      try { pdf.stopRecording() } catch { rejected = true }
      return { started, edited, rejected, recording: pdf.isRecording() }
    }, variant === 'password' ? 'Name' : 'Private')
    expect(result).toEqual({ started: true, edited: true, rejected: true, recording: false })
  })
}

test('a reset-only button updates a hidden field without exposing an editable widget', async ({ page }) => {
  await page.goto('/')
  await page.locator('.file-picker-host input[type=file]').setInputFiles({
    name: 'hidden-reset.pdf', mimeType: 'application/pdf', buffer: submissionFixture(0, true, 'hiddenReset'),
  })
  const bench = page.locator('.pdf-workbench')
  await bench.getByRole('tab', { name: '插入', exact: true }).click()
  await bench.getByRole('button', { name: '表单工具', exact: true }).click()
  await bench.getByRole('button', { name: '开始填写', exact: true }).click()
  await expect(bench.getByRole('textbox', { name: 'Private' })).toHaveCount(0)
  await bench.locator('.pdf-viewport').getByRole('button', { name: 'Send application' }).click()
  expect(await evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    const id = pdf.getFormActions()[0]!.id
    return [pdf.resetFormByAction(id), pdf.undo(), pdf.redo(), pdf.resetFormByAction(id)]
  })).toEqual([false, true, true, false])
  expect(await evaluateWorkbench(page, async ({ officeAPI }) => {
    const snapshot = officeAPI.getActivePdf()!.save()
    const copy = await officeAPI.restorePdf(snapshot, { id: 'hidden-reset-snapshot', makeCurrent: false })
    try {
      const action = copy.getFormActions()[0]!
      return [copy.resetFormByAction(action.id), copy.save().pages[0]?.formValues?.length]
    } finally { officeAPI.closePdf(copy.getId()) }
  })).toEqual([false, 1])
  const downloading = page.waitForEvent('download')
  await bench.locator('.pdf-viewport').press('ControlOrMeta+s')
  const path = await (await downloading).path()
  if (!path) throw new Error('Expected saved AcroForm')
  expect(await evaluateWorkbench(page, async ({ officeAPI }, data) => {
    const copy = await officeAPI.openPdf(new File([new Uint8Array(data)], 'hidden.pdf', { type: 'application/pdf' }), { makeCurrent: false })
    try {
      const id = copy.getFormActions()[0]!.id
      return [copy.canResetFormByAction(id), copy.resetFormByAction(id), copy.getFormFields().some(field => field.name === 'Private')]
    } finally { officeAPI.closePdf(copy.getId()) }
  }, Array.from(await readFile(path)))).toEqual([true, false, false])
})
