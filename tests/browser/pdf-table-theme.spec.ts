import { expect, test, type Page } from '@playwright/test'
import { evaluateWorkbench } from './helpers/workbench-runtime'

async function setup(page: Page, layout: 'classic' | 'grid', direction: 'ltr' | 'rtl' = 'ltr') {
  await page.setViewportSize({ width: 1800, height: 1000 })
  await page.goto('/')
  await page.getByRole('navigation', { name: '工作台', exact: true }).getByRole('tab', { name: 'PDF', exact: true }).click()
  await expect(page.locator('[data-pdf-current-page=true] .pdf-page-canvas [data-render-backend]').first()).toBeVisible()
  const original = await evaluateWorkbench(page, ({ officeAPI, studio }, settings) => {
    officeAPI.setRibbonType(settings.layout)
    studio.regionalSettings.setDirection(settings.direction)
    const pdf = officeAPI.getActivePdf()!, first = pdf.getPageByIndex(0)!
    const table = first.insertTable({ left: 60, top: 80, width: 320, height: 160, rowCount: 2, columnCount: 2,
      cellTexts: ['Heading', 'Hidden', 'Body', 'Local'], options: { firstRow: false, bandRow: true } })
    table.getCell(0, 1).setStyle({ fill: '#123456', fontFamily: 'Courier', bold: false })
    table.getCell(1, 1).setStyle({ fill: '#fedcba', fontColor: '#369' })
    table.merge({ top: 0, left: 0, bottom: 0, right: 1 })
    studio.executeCommandSync('pdf.ui.select-object', { unitId: pdf.getId() })
    const object = table.getData()
    return { unitId: pdf.getId(), pageId: first.getId(), objectId: table.getId(), revision: pdf.getRevision(), body: object.body,
      point: { x: (object.bounds[0] + object.bounds[2]) / 2, y: (object.bounds[1] + object.bounds[3]) / 2 } }
  }, { layout, direction })
  const workbench = page.locator('.pdf-workbench'), viewport = workbench.locator('.pdf-viewport')
  const paper = viewport.locator('[data-pdf-current-page="true"] .pdf-page-canvas')
  await expect(paper).toHaveAttribute('aria-busy', 'false')
  await expect(paper).toHaveAttribute('data-pdf-object-tool', 'select-object')
  const box = (await paper.boundingBox())!
  await paper.click({ position: { x: original.point.x * box.width, y: original.point.y * box.height } })
  await expect(paper).toHaveAttribute('data-pdf-selected-object', original.objectId)
  await workbench.getByRole('tab', { name: '表格', exact: true }).click()
  const body = () => evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPageByIndex(0)!.getTables()[0]!.getData().body)
  const revision = () => evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())
  const trigger = workbench.getByRole('button', { name: '表格主题', exact: true })
  const gallery = page.getByRole('dialog', { name: '表格主题', exact: true })
  return { workbench, viewport, paper, original, body, revision, trigger, gallery }
}

for (const layout of ['classic', 'grid'] as const) {
  for (const direction of ['ltr', 'rtl'] as const) {
    test(`PDF ${layout} ${direction} theme gallery retains options, local cells, history and native appearance`, async ({ page }) => {
      const { viewport, original, body, revision, trigger, gallery } = await setup(page, layout, direction)
      await trigger.click()
      await expect(gallery.locator('.pdf-table-theme-preset')).toHaveCount(64)
      await expect(gallery.getByRole('checkbox', { name: '隔行底色', exact: true })).toBeChecked()
      await expect(gallery.getByRole('checkbox', { name: '标题行', exact: true })).not.toBeChecked()
      await gallery.getByRole('checkbox', { name: '首列', exact: true }).check()
      await expect(gallery).toBeVisible()
      await expect.poll(revision).toBe(original.revision + 1)
      await gallery.getByRole('button', { name: '最佳匹配 5', exact: true }).click()
      await expect(gallery).toBeHidden()
      await expect.poll(revision).toBe(original.revision + 2)
      const saved = await body()
      expect(saved.theme).toMatchObject({ styleId: 'univerGreenHeaderBandedRows', options: { firstRow: false, firstCol: true, bandRow: true },
        snapshot: { id: 'univerGreenHeaderBandedRows', name: 'Green Header Banded Rows' } })
      expect(saved.cells).toEqual(original.body.cells)
      expect(saved.merges).toEqual(original.body.merges)
      await viewport.press('ControlOrMeta+z')
      await viewport.press('ControlOrMeta+z')
      await expect.poll(body).toEqual(original.body)
      await viewport.press('ControlOrMeta+y')
      await viewport.press('ControlOrMeta+y')
      await expect.poll(body).toEqual(saved)
      // Both edits and all four undo/redo operations advance the revision.
      const afterHistory = await revision()
      expect(afterHistory).toBe(original.revision + 6)
      const native = await evaluateWorkbench(page, async ({ officeAPI }) => {
        const current = officeAPI.getActivePdf()!, first = current.getPageByIndex(0)!, table = first.getTables()[0]!
        const layout = await current.getContentLayout(first.getId(), table.getId())
        const reopened = await officeAPI.openPdf(await current.exportPdf(), { makeCurrent: false })
        try {
          const first = reopened.getPageByIndex(0)!, table = first.getTables()[0]!
          return { body: table.getData().body, layout, reopenedLayout: await reopened.getContentLayout(first.getId(), table.getId()) }
        } finally { officeAPI.closePdf(reopened.getId()) }
      })
      expect(native.body).toEqual(saved)
      expect(native.layout).toHaveLength(3)
      expect(native.reopenedLayout).toEqual(native.layout)
      expect(native.layout[2]!.fill).toEqual([254 / 255, 220 / 255, 186 / 255])
      await evaluateWorkbench(page, ({ studio }) => {
        const theme = studio.workbenchTheme.getCurrentTheme()
        theme.green[600] = '#000000'
        studio.workbenchTheme.setTheme(theme)
        studio.workbenchTheme.toggleDarkMode(true)
      })
      expect(await body()).toEqual(saved)
      expect(await revision()).toBe(afterHistory)
    })
  }

  test(`PDF ${layout} theme operations honor UI cancellation, native locks and the selected object`, async ({ page }) => {
    const { original, body, revision, trigger, gallery } = await setup(page, layout)
    await evaluateWorkbench(page, ({ studio }) => {
      const veto = studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === 'pdf.ui.table-theme') event.cancel = true })
      Object.assign(window, { releasePdfThemeVeto: () => veto.dispose() })
    })
    await trigger.click()
    await gallery.getByRole('button', { name: '最佳匹配 2', exact: true }).click()
    expect(await body()).toEqual(original.body)
    expect(await revision()).toBe(original.revision)
    await page.evaluate(() => (window as Window & { releasePdfThemeVeto(): void }).releasePdfThemeVeto())
    await evaluateWorkbench(page, ({ studio }, unitId) => {
      const lock = studio.acquireCommandLock(['pdf.command.update-content-object'], { id: 'table-theme-native-lock', message: 'Locked table' }, { unitId })
      Object.assign(window, { releasePdfThemeLock: () => lock.dispose() })
    }, original.unitId)
    await expect(trigger).toBeDisabled()
    const locked = await evaluateWorkbench(page, ({ studio }, request) => studio.executeCommandSync('pdf.ui.table-theme', {
      ...request, tableTheme: { styleId: 'univerPrimaryHeader', options: { firstRow: true } },
    }), { unitId: original.unitId, pageId: original.pageId, objectId: original.objectId })
    expect(locked).toBe(false)
    expect(await body()).toEqual(original.body)
    await page.evaluate(() => (window as Window & { releasePdfThemeLock(): void }).releasePdfThemeLock())
    await expect(trigger).toBeEnabled()
    const invalidTarget = await evaluateWorkbench(page, ({ studio }, request) => studio.executeCommandSync('pdf.ui.table-theme', {
      ...request, objectId: 'different-table', tableTheme: { styleId: 'univerPrimaryHeader' },
    }), { unitId: original.unitId, pageId: original.pageId })
    expect(invalidTarget).toBe(false)
    expect(await body()).toEqual(original.body)
    expect(await revision()).toBe(original.revision)
  })
}
