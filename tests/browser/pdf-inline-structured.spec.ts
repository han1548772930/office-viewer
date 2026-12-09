import { expect, test } from '@playwright/test'
import { evaluateWorkbench } from './helpers/workbench-runtime'

for (const rotation of [0, 90] as const) {
  test(`PDF Canvas structured input keeps record identity and one history transaction at ${rotation} degrees`, async ({ page }) => {
    await page.goto('/')
    await page.getByRole('navigation', { name: '工作台' }).getByRole('tab', { name: 'PDF', exact: true }).click()
    const workbench = page.locator('.pdf-workbench'), viewport = workbench.locator('.pdf-viewport')
    const identity = await evaluateWorkbench(page, ({ officeAPI, studio }, rotation) => {
      const pdf = officeAPI.getActivePdf()!, target = pdf.getPageByIndex(0)!
      const paragraph = target.insertParagraph({ left: 50, top: 60, width: 260, height: 160, text: 'BeforeAfter' })
      if (rotation) target.rotate(rotation)
      studio.executeCommandSync('pdf.ui.select-object', { unitId: pdf.getId() })
      studio.executeCommandSync('pdf.ui.set-zoom', { unitId: pdf.getId(), zoom: 'fit-page' })
      return { object: paragraph.getId(), record: paragraph.getBlocks()[0]!.id }
    }, rotation)
    const paper = workbench.locator('[data-pdf-current-page="true"] .pdf-page-canvas')
    await expect(paper).toHaveAttribute('aria-busy', 'false')
    const target = await evaluateWorkbench(page, async ({ officeAPI }, id) => {
      const pdf = officeAPI.getActivePdf()!, page = pdf.getPageByIndex(0)!, object = page.getContentObjects().find(item => item.id === id)!
      const record = (await pdf.getContentLayout(page.getId(), id))[0]!
      const geometry = page.getGeometry(), rotation = (geometry.rotation - object.basisRotation + 360) % 360
      const width = geometry.rotation % 180 ? geometry.height : geometry.width, height = geometry.rotation % 180 ? geometry.width : geometry.height
      const boxW = (object.bounds[2] - object.bounds[0]) * width, boxH = (object.bounds[3] - object.bounds[1]) * height
      const w = rotation % 180 ? boxH : boxW, h = rotation % 180 ? boxW : boxH, angle = (rotation + object.angle) * Math.PI / 180
      const x = ((record.bounds[0] + record.bounds[2]) / 2 - .5) * w, y = ((record.bounds[1] + record.bounds[3]) / 2 - .5) * h
      return { x: (object.bounds[0] + object.bounds[2]) / 2 + (x * Math.cos(angle) - y * Math.sin(angle)) / width,
        y: (object.bounds[1] + object.bounds[3]) / 2 + (x * Math.sin(angle) + y * Math.cos(angle)) / height }
    }, identity.object)
    const box = (await paper.boundingBox())!
    await paper.dblclick({ position: { x: target.x * box.width, y: target.y * box.height } })
    const input = paper.getByRole('textbox', { name: '编辑页内文字' })
    await expect(input).toBeFocused()
    await expect(paper.locator('.pdf-inline-text')).toHaveAttribute('data-pdf-record-id', identity.record)
    await input.evaluate(element => (element as HTMLTextAreaElement).setSelectionRange(6, 6))
    await input.press('Enter')
    await expect(input).toHaveValue('After')
    await expect(paper.locator('.pdf-inline-text')).toHaveAttribute('aria-busy', 'false')
    await evaluateWorkbench(page, ({ studio }) => {
      const guard = studio.events.addEvent('BeforeCommandExecute', event => {
        if (event.id === 'pdf.ui.delete-text-record-boundary') event.cancel = true
      })
      Object.assign(window, { releasePdfRecordBoundary: () => guard.dispose() })
    })
    await input.evaluate(element => (element as HTMLTextAreaElement).setSelectionRange(0, 0))
    await input.press('Backspace')
    await expect(input).toHaveValue('After')
    await page.evaluate(() => (window as Window & { releasePdfRecordBoundary: () => void }).releasePdfRecordBoundary())
    await input.press('Backspace')
    await expect(input).toHaveValue('BeforeAfter')
    await expect(paper.locator('.pdf-inline-text')).toHaveAttribute('data-pdf-record-id', identity.record)
    await expect.poll(() => input.evaluate(element => (element as HTMLTextAreaElement).selectionStart)).toBe(6)
    await input.press('Enter')
    await expect(input).toHaveValue('After')
    await expect(paper.locator('.pdf-inline-text')).toHaveAttribute('aria-busy', 'false')
    await input.fill('Second')
    await input.dispatchEvent('compositionstart')
    await evaluateWorkbench(page, ({ studio, officeAPI }) => {
      const lock = studio.acquireCommandLock(['pdf.command.update-content-object'],
        { id: 'pdf-inline-lock', message: '暂时锁定编辑' }, { unitId: officeAPI.getActivePdf()!.getId() })
      Object.assign(window, { releasePdfInlineLock: () => lock.dispose() })
    })
    await expect(input).not.toHaveAttribute('readonly')
    const blocked = await evaluateWorkbench(page, ({ officeAPI, studio }) => studio.executeCommandSync('pdf.ui.hand', { unitId: officeAPI.getActivePdf()!.getId() }))
    expect(blocked).toBe(false)
    await expect(input).toBeVisible()
    await input.dispatchEvent('compositionend')
    await expect(input).toHaveAttribute('readonly')
    await input.press('ControlOrMeta+Enter')
    await expect(input).toHaveValue('Second')
    await page.evaluate(() => (window as Window & { releasePdfInlineLock: () => void }).releasePdfInlineLock())
    await expect(input).not.toHaveAttribute('readonly')
    await input.press('ControlOrMeta+Enter')
    await expect(input).toBeHidden()
    const records = () => evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPageByIndex(0)!.getParagraphs()[0]!.getBlocks())
    await expect.poll(async () => (await records()).map(record => record.text)).toEqual(['Before', 'Second'])
    await viewport.press('ControlOrMeta+z')
    await expect.poll(async () => (await records()).map(record => record.text)).toEqual(['BeforeAfter'])
    await viewport.press('ControlOrMeta+y')
    await expect.poll(async () => (await records()).map(record => record.text)).toEqual(['Before', 'Second'])
  })
}

test('PDF native content layout shares view permissions, cancellation and command locks without content history', async ({ page }) => {
  await page.goto('/')
  const result = await evaluateWorkbench(page, async ({ officeAPI, studio }) => {
    const pdf = officeAPI.createPdf({ name: 'Layout command' }), target = pdf.getPageByIndex(0)!
    const block = target.insertParagraph({ left: 50, top: 60, width: 200, height: 120, text: 'Layout' })
    const revision = pdf.getRevision(), request = () => pdf.getContentLayout(target.getId(), block.getId())
    const cancelled = studio.events.addEvent('BeforeCommandExecute', event => {
      if (event.unitId === pdf.getId() && event.id === 'pdf.operation.layout-content') event.cancel = true
    })
    const eventRejected = await request().then(() => false, () => true)
    cancelled.dispose()
    const lock = studio.acquireCommandLock(['pdf.operation.layout-content'], { id: 'layout-test', message: 'Locked' }, { unitId: pdf.getId() })
    const lockRejected = await request().then(() => false, () => true)
    lock.dispose()
    const guard = officeAPI.registerPdfPermissionProvider(pdf.getId(), ({ action }) => action !== 'view')
    const denied = await request().then(() => false, () => true)
    guard.dispose()
    const records = await request()
    const controller = new AbortController(); controller.abort()
    const aborted = await pdf.getContentLayout(target.getId(), block.getId(), { signal: controller.signal }).then(() => false, () => true)
    return { eventRejected, lockRejected, denied, aborted, records: records.map(record => record.id), expected: block.getBlocks()[0]!.id,
      revision, after: pdf.getRevision() }
  })
  expect(result).toMatchObject({ eventRejected: true, lockRejected: true, denied: true, aborted: true, after: result.revision })
  expect(result.records).toEqual([result.expected])
})
