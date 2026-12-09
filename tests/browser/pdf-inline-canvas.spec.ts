import { expect, test } from '@playwright/test'
import { evaluateWorkbench } from './helpers/workbench-runtime'

for (const scenario of [{ rotation: 0, direction: 'ltr' }, { rotation: 90, direction: 'rtl' }, { rotation: 0, direction: 'vertical' }] as const) {
  test(`PDF mixed Canvas input uses native caret and retains runs through history and reopen: ${scenario.direction}/${scenario.rotation}`, async ({ page }) => {
    await page.goto('/')
    await page.getByRole('navigation', { name: '工作台' }).getByRole('tab', { name: 'PDF', exact: true }).click()
    const workbench = page.locator('.pdf-workbench'), viewport = workbench.locator('.pdf-viewport')
    const initial = await evaluateWorkbench(page, ({ officeAPI, studio }, scenario) => {
      const pdf = officeAPI.getActivePdf()!, target = pdf.getPageByIndex(0)!
      const paragraph = target.insertParagraph({ left: 70, top: 60, width: 300, height: 240, text: 'A😀B\nאב C' })
      const record = paragraph.getBlocks()[0]!.id
      paragraph.setBlockTextRuns(record, [
        { start: 0, end: 1, textStyle: { fontSize: 12 } },
        { start: 1, end: 3, textStyle: { fontSize: 30, bold: true, fill: '#ff0000' } },
        { start: 3, end: 9, textStyle: { fontSize: 18, underline: true } },
      ])
      target.updateContentObject(paragraph.getId(), { direction: scenario.direction, angle: 17 })
      if (scenario.rotation) target.rotate(scenario.rotation)
      studio.executeCommandSync('pdf.ui.select-object', { unitId: pdf.getId() })
      studio.executeCommandSync('pdf.ui.set-zoom', { unitId: pdf.getId(), zoom: 'fit-page' })
      return { object: paragraph.getId(), record, revision: pdf.getRevision(), body: paragraph.getData().body }
    }, scenario)
    const paper = workbench.locator('[data-pdf-current-page="true"] .pdf-page-canvas')
    await expect(paper).toHaveAttribute('aria-busy', 'false')
    const points = await evaluateWorkbench(page, async ({ officeAPI }, id) => {
      const pdf = officeAPI.getActivePdf()!, target = pdf.getPageByIndex(0)!, object = target.getContentObjects().find(item => item.id === id)!
      const layout = (await pdf.getContentLayout(target.getId(), id))[0]!
      const glyph = layout.textRuns!.flatMap(run => run.glyphs ?? []).find(glyph => glyph.start === 1)!
      const page = target.getGeometry(), rotation = (page.rotation - object.basisRotation + 360) % 360
      const width = page.rotation % 180 ? page.height : page.width, height = page.rotation % 180 ? page.width : page.height
      const objectWidth = (object.bounds[2] - object.bounds[0]) * width, objectHeight = (object.bounds[3] - object.bounds[1]) * height
      const w = rotation % 180 ? objectHeight : objectWidth, h = rotation % 180 ? objectWidth : objectHeight
      const angle = (rotation + object.angle) * Math.PI / 180
      const point = (segment: readonly number[]) => {
        const x = ((segment[0]! + segment[2]!) / 2 - .5) * w, y = ((segment[1]! + segment[3]!) / 2 - .5) * h
        return { x: (object.bounds[0] + object.bounds[2]) / 2 + (x * Math.cos(angle) - y * Math.sin(angle)) / width,
          y: (object.bounds[1] + object.bounds[3]) / 2 + (x * Math.sin(angle) + y * Math.cos(angle)) / height }
      }
      return { leading: point(glyph.leading), trailing: point(glyph.trailing),
        forward: object.direction === 'vertical' ? 'ArrowDown' : glyph.trailing[0] > glyph.leading[0] ? 'ArrowRight' : 'ArrowLeft' }
    }, initial.object)
    const pageBox = (await paper.boundingBox())!
    await paper.dblclick({ position: { x: points.leading.x * pageBox.width, y: points.leading.y * pageBox.height } })
    const input = paper.getByRole('textbox', { name: '编辑页内文字' }), editor = paper.locator('.pdf-inline-text')
    await expect(input).toBeFocused()
    await expect(editor).toHaveClass(/pdf-inline-canvas/)
    await expect(editor.locator('canvas')).toBeVisible()
    await page.mouse.click(pageBox.x + points.leading.x * pageBox.width, pageBox.y + points.leading.y * pageBox.height)
    await expect.poll(() => input.evaluate(element => (element as HTMLTextAreaElement).selectionStart)).toBe(1)
    await input.press(points.forward)
    await expect.poll(() => input.evaluate(element => (element as HTMLTextAreaElement).selectionStart)).toBe(3)
    await page.mouse.move(pageBox.x + points.leading.x * pageBox.width, pageBox.y + points.leading.y * pageBox.height)
    await page.mouse.down()
    await page.mouse.move(pageBox.x + points.trailing.x * pageBox.width, pageBox.y + points.trailing.y * pageBox.height, { steps: 4 })
    await page.mouse.up()
    await expect.poll(() => input.evaluate(element => [(element as HTMLTextAreaElement).selectionStart, (element as HTMLTextAreaElement).selectionEnd])).toEqual([1, 3])
    await input.press('X')
    await expect(input).toHaveValue('AXB\nאב C')
    await expect(editor).toHaveAttribute('data-pdf-layout-current', 'true')
    await input.dispatchEvent('compositionstart')
    await expect(editor).not.toHaveClass(/pdf-inline-canvas/)
    await input.dispatchEvent('compositionend')
    await expect(editor).toHaveClass(/pdf-inline-canvas/)
    await input.press('ControlOrMeta+Enter')
    await expect(input).toBeHidden()
    const saved = await evaluateWorkbench(page, ({ officeAPI }) => {
      const pdf = officeAPI.getActivePdf()!
      return { revision: pdf.getRevision(), body: pdf.getPageByIndex(0)!.getParagraphs()[0]!.getData().body }
    })
    expect(saved.revision).toBe(initial.revision + 1)
    expect(saved.body).toMatchObject({ blocks: [{ text: 'AXB\nאב C', textRuns: [
      { start: 0, end: 1, textStyle: { fontSize: 12 } },
      { start: 1, end: 2, textStyle: { fontSize: 30, bold: true } },
      { start: 2, end: 8, textStyle: { fontSize: 18, underline: true } },
    ] }] })
    const body = () => evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPageByIndex(0)!.getParagraphs()[0]!.getData().body)
    await viewport.press('ControlOrMeta+z'); await expect.poll(body).toEqual(initial.body)
    await viewport.press('ControlOrMeta+y'); await expect.poll(body).toEqual(saved.body)
    const reopened = await evaluateWorkbench(page, async ({ officeAPI }) => {
      const restored = await officeAPI.openPdf(await officeAPI.getActivePdf()!.exportPdf(), { makeCurrent: false })
      try {
        const target = restored.getPageByIndex(0)!, paragraph = target.getParagraphs()[0]!
        return { body: paragraph.getData().body, layout: await restored.getContentLayout(target.getId(), paragraph.getId()) }
      } finally { officeAPI.closePdf(restored.getId()) }
    })
    expect(reopened.body).toEqual(saved.body)
    expect(reopened.layout[0]!.textRuns!.flatMap(run => run.glyphs ?? [])).toEqual(expect.arrayContaining([
      expect.objectContaining({ start: 1, end: 2, displayText: 'X', line: 0 }),
    ]))
  })
}
