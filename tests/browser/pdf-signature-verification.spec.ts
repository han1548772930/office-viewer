import { expect, test } from '@playwright/test'
import { readFile } from 'node:fs/promises'
import { evaluateWorkbench } from './helpers/workbench-runtime'

test('PDF Facade verifies a native detached CMS through the production Worker', async ({ page }) => {
  const source = await readFile(new URL('../../crates/office-pdf/tests/fixtures/signed-detached.pdf', import.meta.url))
  const altered = Buffer.from(source)
  const edit = altered.indexOf('Signed fixture content')
  expect(edit).toBeGreaterThan(0)
  altered.write('Edited', edit, 'ascii')

  await page.goto('/')
  const inspect = (payload: Uint8Array) => evaluateWorkbench(page, async ({ officeAPI }, bytes) => {
    const pdf = await officeAPI.openPdf(new File([Uint8Array.from(bytes)], 'Signed.pdf', { type: 'application/pdf' }), { makeCurrent: false })
    try { return await pdf.getDigitalSignaturesAsync() }
    finally { officeAPI.closePdf(pdf.getId()) }
  }, Array.from(payload))

  expect(await inspect(source)).toEqual([expect.objectContaining({
    fieldName: 'Approval', subFilter: 'adbe.pkcs7.detached', certSubject: 'CN=Office PDF Signature Fixture',
    status: 'valid', digestValid: true, cryptographicValid: true, currentRevision: true, trust: 'untrusted',
  })])
  expect(await inspect(altered)).toEqual([expect.objectContaining({
    fieldName: 'Approval', status: 'modified', digestValid: false, cryptographicValid: null,
  })])
})
