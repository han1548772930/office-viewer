import { readFileSync } from 'node:fs'
import { expect, test, type Page } from '@playwright/test'
import type { DocumentModel } from '../../packages/office-studio/src/domain/model'
import type { DocumentLayout } from '../../packages/office-studio/src/features/document/layout/document-layout'
import { evaluateWorkbench } from './helpers/workbench-runtime'

type WorkbenchSnapshot = {
  text: string
  fontFamilies: string[]
  blocks: string[]
  hasPng: boolean
  controls: Array<{ type: string; startOffset: number; endOffset: number }>
}

async function snapshot(page: import('@playwright/test').Page): Promise<WorkbenchSnapshot> {
  return page.evaluate(() => {
    const root = document.querySelector<HTMLElement>('.document-workbench')
    let component = root?.__vueParentComponent
    while (component && component.type?.__name !== 'DocumentWorkbench') component = component.parent
    const state = component?.setupState as { model?: { blocks?: Array<{ type: string; runs?: Array<{ text: string; fontFamily: string }> }>; contentControls?: Array<{ type: string; startOffset: number; endOffset: number }> } } | undefined
    const model = state?.model
    const runs = model?.blocks?.flatMap((block) => block.runs ?? []) ?? []
    return {
      text: runs.map((run) => run.text).join(''),
      fontFamilies: runs.map((run) => run.fontFamily),
      blocks: model?.blocks?.map((block) => block.type) ?? [],
      hasPng: model !== undefined && JSON.stringify(model).includes('data:image/png;base64,'),
      controls: model?.contentControls?.map(({ type, startOffset, endOffset }) => ({ type, startOffset, endOffset })) ?? [],
    }
  })
}

test.beforeEach(async ({ page }) => {
  page.on('pageerror', error => console.error(error.stack ?? error.message))
  await page.goto('/')
  await page.getByRole('tab', { name: '文档', exact: true }).click()
  await expect(page.locator('.document-workbench')).toBeVisible()
  await page.getByRole('region', { name: '文档画布编辑区', exact: true }).waitFor()
})

test('a chart data sheet is cancelled or adopted before one document transaction and reopens from DOCX', async ({ page }) => {
  const before = await evaluateWorkbench(page, async ({ studio }) => {
    const history = studio.editor.history.units[studio.activeDocumentId]
    return { undo: history.undo.length, chartCount: studio.getDocumentModel(studio.activeDocumentId)?.charts?.length ?? 0 }
  })
  const ribbon = page.locator('.document-workbench').getByTestId('workbench-ribbon')
  await ribbon.getByRole('tab', { name: '插入', exact: true }).click()
  await ribbon.getByRole('button', { name: '图表', exact: true }).click()
  const chart = page.getByRole('dialog', { name: '插入图表', exact: true })
  await chart.getByRole('tab', { name: '数据', exact: true }).click()
  await chart.getByRole('button', { name: '添加数据行', exact: true }).click()
  const open = chart.getByRole('button', { name: '编辑数据表', exact: true })
  const data = page.getByRole('dialog', { name: '编辑图表数据', exact: true })
  async function enterFormula(text: string): Promise<void> {
    const nameBox = data.getByRole('textbox', { name: '名称框', exact: true })
    await nameBox.fill('B2')
    await nameBox.press('Enter')
    const formula = data.getByRole('textbox', { name: '公式编辑', exact: true })
    await formula.fill(text)
    await formula.press('Enter')
  }
  await open.click()
  await enterFormula('=2+6')
  await data.getByRole('button', { name: /^取\s*消$/ }).click()
  await expect(data).toBeHidden()
  await expect(open).toBeFocused()

  await open.click()
  await enterFormula('=1/2')
  await data.getByRole('button', { name: '采用数据', exact: true }).click()
  await expect(data).toBeHidden()
  const draftHistory = await evaluateWorkbench(page, async ({ studio }) => {
    return studio.editor.history.units[studio.activeDocumentId].undo.length
  })
  expect(draftHistory).toBe(before.undo)
  await chart.getByRole('button', { name: /^插\s*入$/ }).click()
  await expect(chart.getByRole('alert')).toHaveCount(0)
  await expect(chart).toBeHidden()

  const result = await evaluateWorkbench(page, async ({ studio, officeAPI }) => {
    const document = officeAPI.getActiveDocument()!
    const chart = document.getModel().charts?.at(-1)
    const history = studio.editor.history.units[studio.activeDocumentId].undo.length
    document.undo()
    const undone = document.getModel().charts?.length ?? 0
    document.redo()
    const file = await officeAPI.exportDocByUnitIdAsync(document.id)
    const reopenedId = file && await officeAPI.importDocToUnitIdAsync(file)
    const reopened = reopenedId && officeAPI.getDocument(reopenedId)
    return { chart: chart?.data, history, undone, reopened: reopened ? reopened.getModel().charts?.at(-1)?.data : undefined }
  })
  expect(result.history).toBe(before.undo + 1)
  expect(result.undone).toBe(before.chartCount)
  expect(result.chart?.records[0]?.[1]).toBe(0.5)
  expect(result.chart?.cells?.['1:1']).toMatchObject({ formula: '=1/2', cachedDataType: 'number' })
  expect(result.reopened).toEqual(result.chart)
})

test('revoking document edit rights closes a live chart data workbench', async ({ page }) => {
  const ribbon = page.locator('.document-workbench').getByTestId('workbench-ribbon')
  await ribbon.getByRole('tab', { name: '插入', exact: true }).click()
  await ribbon.getByRole('button', { name: '图表', exact: true }).click()
  const chart = page.getByRole('dialog', { name: '插入图表', exact: true })
  await chart.getByRole('tab', { name: '数据', exact: true }).click()
  await chart.getByRole('button', { name: '编辑数据表', exact: true }).click()
  const data = page.getByRole('dialog', { name: '编辑图表数据', exact: true })
  await expect(data.getByRole('grid', { name: '工作表画布', exact: true })).toBeVisible()
  await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const document = officeAPI.getActiveDocument()!
    document.setPermissionRules([{
      id: 'chart-grid-denied-edit', scope: 'document', action: 'edit', effect: 'deny',
      userIds: [studio.currentUserId],
    }])
  })
  await expect(data).toBeHidden()
  await expect(chart.getByRole('button', { name: '编辑数据表', exact: true })).toBeDisabled()
})

test('an antdv-next font selection retains the Canvas text range', async ({ page }) => {
  const bridge = page.getByLabel('文档文字输入')
  await bridge.focus()
  await bridge.pressSequentially('选区保留')
  await bridge.press('Control+A')
  const font = page.locator('.document-workbench').getByRole('combobox', { name: '字体', exact: true })
  await font.click()
  await font.fill('Georgia')
  await page.locator('.ant-select-dropdown:visible .ant-select-item').filter({ hasText: 'Georgia' }).click()
  const result = await snapshot(page)
  expect(result.text).toBe('选区保留')
  expect(result.fontFamilies).toContain('Georgia')
})

test('Canvas drag commits the selection between the visible text positions', async ({ page }) => {
  const text = 'Drag text stays selected'
  await page.getByLabel('文档文字输入').focus()
  await page.keyboard.insertText(text)
  const target = () => page.evaluate(value => {
    const scroller = document.querySelector<HTMLElement>('.document-scroll')
    let component = document.querySelector<HTMLElement>('.document-workbench')?.__vueParentComponent
    while (component && component.type?.__name !== 'DocumentWorkbench') component = component.parent
    type Layout = import('../../packages/office-studio/src/features/document/layout/document-layout').DocumentLayout
    type Selection = import('../../packages/office-studio/src/features/document/model/document-model').DocumentSelection
    const state = component?.setupState as { canvasRef?: { getLayout(): Layout }; selection?: Selection; zoom?: number } | undefined
    const layout = state?.canvasRef?.getLayout()
    const line = layout?.lines.find(line => line.glyphs.map(glyph => glyph.text).join('') === value)
    const first = line?.glyphs[0], last = line?.glyphs.at(-1)
    if (!scroller || !layout || !line || !first || !last) return undefined
    const bounds = scroller.getBoundingClientRect(), scale = (state?.zoom ?? 100) / 100
    const x = bounds.left + Math.max(0, (scroller.clientWidth - layout.width * scale) / 2) - scroller.scrollLeft
    const y = bounds.top + (line.y + line.height / 2) * scale - scroller.scrollTop
    return { start: x + (first.x + first.width * 0.1) * scale, end: x + (last.x + last.width * 0.9) * scale, y,
      selection: state?.selection, paragraph: line.target.blockId }
  }, text)
  await expect.poll(async () => (await target())?.paragraph).toBeTruthy()
  const positions = (await target())!
  await page.mouse.move(positions.start, positions.y)
  await page.mouse.down()
  await page.mouse.move(positions.end, positions.y, { steps: 8 })
  await page.mouse.up()
  await expect.poll(async () => {
    const selection = (await target())?.selection
    return [selection?.anchor.blockId, selection?.anchor.offset, selection?.focus.blockId, selection?.focus.offset]
  }).toEqual([positions.paragraph, 0, positions.paragraph, text.length])
})

test('Canvas input bridge commits Chinese composition as one undoable edit', async ({ page }) => {
  const bridge = page.getByLabel('文档文字输入')
  await bridge.focus()
  await bridge.evaluate((element) => {
    element.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true, data: '' }))
    element.dispatchEvent(new CompositionEvent('compositionupdate', { bubbles: true, data: '中文输入' }))
    element.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true, data: '中文输入' }))
  })
  await expect.poll(async () => (await snapshot(page)).text).toBe('中文输入')
  await bridge.focus()
  await bridge.press('Control+Z')
  await expect.poll(async () => (await snapshot(page)).text).toBe('')
  await page.getByTestId('workbench-ribbon').getByRole('button', { name: '重做', exact: true }).click()
  await expect.poll(async () => (await snapshot(page)).text).toBe('中文输入')
})

test('Docs font picker applies Chinese sizes and half-point input through history and snapshots', async ({ page }) => {
  const bridge = page.getByRole('textbox', { name: '文档文字输入', exact: true })
  await bridge.focus()
  await page.keyboard.insertText('字号检查')
  await expect.poll(async () => (await snapshot(page)).text).toBe('字号检查')
  await bridge.press('Control+Home')
  await bridge.press('Control+Shift+End')

  const format = () => evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const doc = officeAPI.getActiveDocument()!, runs = doc.getModel().blocks[0].runs
    return { sizes: [...new Set(runs.filter(run => run.text).map(run => run.fontSize))],
      undo: studio.editor.history.units[doc.id]?.undo.length ?? 0 }
  })
  const before = await format()
  const size = page.locator('.document-workbench').getByTestId('workbench-ribbon').getByRole('combobox', { name: '字号', exact: true })
  await size.click()
  const sizes = page.locator('.ant-select-dropdown:visible')
  await sizes.hover()
  await page.mouse.wheel(0, -320)
  await sizes.getByText('五号', { exact: true }).click()
  await expect.poll(format).toEqual({ sizes: [10.5], undo: before.undo + 1 })
  await expect(size).toHaveValue('五号')

  await size.fill('12,6')
  await size.press('Enter')
  await expect.poll(format).toEqual({ sizes: [13], undo: before.undo + 2 })
  await expect(size).toHaveValue('13')
  await size.fill('350')
  await size.press('Enter')
  await expect.poll(format).toEqual({ sizes: [350], undo: before.undo + 3 })
  await expect(bridge).toBeFocused()
  await bridge.press('Control+z')
  await expect.poll(format).toEqual({ sizes: [13], undo: before.undo + 2 })
  await bridge.press('Control+Shift+z')
  await expect.poll(format).toEqual({ sizes: [350], undo: before.undo + 3 })

  const saved = await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const current = officeAPI.getActiveDocument()!, id = 'docs-font-size-reopened'
    const reopened = officeAPI.createDocument({ ...current.save(), id }, { makeCurrent: false })
    try { return reopened.getModel().blocks[0].runs.filter(run => run.text).map(run => [run.text, run.fontSize]) }
    finally { studio.disposeUnit(id) }
  })
  expect(saved).toEqual([['字号检查', 350]])
})

for (const variant of ['classic', 'grid'] as const) test(`Home line spacing in ${variant} overflow edits the selected paragraphs and reopens`, async ({ page }) => {
  await page.setViewportSize({ width: 640, height: 900 })
  await evaluateWorkbench(page, ({ officeAPI }, variant) => {
    const base = officeAPI.getActiveDocument()!.getModel(), template = base.blocks[0]
    officeAPI.setRibbonType(variant)
    officeAPI.createDocument({ ...base, id: 'line-spacing-overflow', blocks: [
      { ...template, id: 'spacing-first', style: { ...template.style, spacingRule: 'exact', lineHeight: 24, spaceAfter: 6 },
        runs: [{ ...template.runs[0], id: 'spacing-first-text', text: 'First paragraph' }] },
      { ...template, id: 'spacing-second', style: { ...template.style, spacingRule: 'auto', lineHeight: 2, spaceAfter: 0 },
        runs: [{ ...template.runs[0], id: 'spacing-second-text', text: 'Second paragraph' }] },
    ] })
  }, variant)
  const spacing = () => evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const doc = officeAPI.getActiveDocument()!
    return { styles: doc.getModel().blocks.map(({ runs, style }) => ({ text: runs.map(run => run.text).join(''),
      rule: style.spacingRule, height: style.lineHeight, after: style.spaceAfter })), undo: studio.editor.history.units[doc.id]?.undo.length ?? 0 }
  })
  await expect.poll(async () => (await spacing()).styles.map(style => style.text)).toEqual(['First paragraph', 'Second paragraph'])
  const before = await spacing(), bridge = page.getByRole('textbox', { name: '文档文字输入', exact: true })
  await bridge.focus()
  await bridge.press(variant === 'classic' ? 'Control+Home' : 'Control+End')
  await bridge.press(variant === 'classic' ? 'Control+Shift+End' : 'Control+Shift+Home')
  const ribbon = page.locator('.document-workbench').getByTestId('workbench-ribbon')
  const more = ribbon.getByRole('button', { name: '更多', exact: true })
  await expect(ribbon.locator('.workbench-ribbon-toolbar.is-grid')).toHaveCount(variant === 'grid' ? 1 : 0)
  await expect(ribbon.getByRole('button', { name: '行距', exact: true })).toHaveCount(0)
  const openLineSpacing = async () => {
    if (await more.getAttribute('aria-expanded') !== 'true') await more.click()
    await page.getByRole('dialog', { name: '更多', exact: true }).getByRole('button', { name: '行距', exact: true }).click()
    return page.getByRole('menu', { name: '行距', exact: true })
  }
  const lineSpacing = await openLineSpacing()
  await expect(lineSpacing.getByRole('menuitem')).toHaveText(['1.0', '1.15', '1.5', '2.0', '2.5', '3.0', '行距参数', '增加段前间距', '删除段后间距'])
  await expect(lineSpacing.locator('.ant-menu-item-selected')).toHaveCount(0)
  await lineSpacing.getByRole('menuitem', { name: '1.5', exact: true }).click()
  const preset = { undo: before.undo + 1, styles: before.styles.map(style => ({ ...style, rule: 'auto', height: 1.5 })) }
  await expect.poll(spacing).toEqual(preset)
  await expect(bridge).toBeFocused()

  const settings = await openLineSpacing()
  await expect(settings.locator('.ant-menu-item-selected')).toHaveText('1.5')
  await settings.getByRole('menuitem', { name: '行距参数', exact: true }).click()
  const panel = page.locator('[data-document-paragraph-settings]')
  await expect(panel).toBeVisible()
  if (variant === 'classic') await expect(page.getByRole('dialog', { name: '更多', exact: true })).toBeHidden()
  expect(await spacing()).toEqual(preset)
  const afterField = panel.getByRole('spinbutton', { name: '段后 (px)', exact: true })
  await expect(afterField).toHaveValue('')
  await afterField.fill('18')
  await afterField.press('Tab')
  const changed = { undo: preset.undo + 1, styles: preset.styles.map(style => ({ ...style, after: 18 })) }
  await expect.poll(spacing).toEqual(changed)
  await panel.getByRole('button', { name: '关闭段落设置', exact: true }).click()
  await expect(bridge).toBeFocused()
  await bridge.press('Control+z')
  await expect.poll(spacing).toEqual(preset)
  await bridge.press('Control+z')
  await expect.poll(spacing).toEqual(before)
  await bridge.press('Control+Shift+z')
  await bridge.press('Control+Shift+z')
  await expect.poll(spacing).toEqual(changed)

  const saved = await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const source = officeAPI.getActiveDocument()!, id = 'line-spacing-overflow-reopened'
    const copy = officeAPI.createDocument({ ...source.saveModel(), id }, { makeCurrent: false })
    try { return copy.getModel().blocks.map(block => [block.style.spacingRule, block.style.lineHeight, block.style.spaceAfter]) }
    finally { studio.disposeUnit(id) }
  })
  expect(saved).toEqual([['auto', 1.5, 18], ['auto', 1.5, 18]])
})

for (const [variant, kind] of [['classic', 'numbered'], ['grid', 'bullet']] as const) {
  test(`Home list level in ${variant} retains ${kind} identity, history and native DOCX content`, async ({ page }) => {
    await evaluateWorkbench(page, ({ officeAPI }, { variant, kind }) => {
      const base = officeAPI.getActiveDocument()!.getModel(), template = base.blocks[0]
      const levels = [0, 1, 4].map(ilvl => ({ ilvl, start: 1, format: kind === 'bullet' ? 'bullet' : 'decimal',
        text: kind === 'bullet' ? ['●', '○', '■'][[0, 1, 4].indexOf(ilvl)] : `%${ilvl + 1}.`,
        indent: { left: 720 * (ilvl + 1), hanging: 360 } }))
      const definition = { abstract: { abstractNumId: 7, levels }, instance: { numId: 9, abstractNumId: 7 }, levels }
      const paragraph = (id: string, text: string, level?: number) => ({ ...template, id,
        type: level === undefined ? 'paragraph' as const : kind, level: level ?? 0,
        runs: [{ ...template.runs[0], id: `${id}-text`, text }],
        metadata: level === undefined ? {} : { numberingListId: 'original-numbering', numberingDefinition: definition },
      })
      officeAPI.setRibbonType(variant)
      officeAPI.createDocument({ ...base, id: `list-level-${variant}`, blocks: [
        paragraph('list-first', 'First list paragraph', 0), paragraph('plain-middle', 'Plain paragraph stays unchanged'),
        paragraph('list-last', 'Last list paragraph', 1),
      ] })
    }, { variant, kind })
    const current = () => evaluateWorkbench(page, ({ officeAPI, studio }) => {
      const doc = officeAPI.getActiveDocument()!
      return { blocks: doc.getModel().blocks, undo: studio.editor.history.units[doc.id]?.undo.length ?? 0 }
    })
    const markers = () => page.evaluate(() => {
      let component = document.querySelector<HTMLElement>('.document-workbench')?.__vueParentComponent
      while (component && component.type?.__name !== 'DocumentWorkbench') component = component.parent
      const state = component?.setupState as { canvasRef?: { getLayout(): DocumentLayout } } | undefined
      return state?.canvasRef?.getLayout().lines.filter(line => line.marker).map(line => line.marker)
    })
    const before = await current(), bridge = page.getByRole('textbox', { name: '文档文字输入', exact: true })
    await expect.poll(markers).toEqual(kind === 'numbered' ? ['1.', '1.'] : ['●', '○'])
    await bridge.focus()
    await bridge.press('Control+Home')
    await bridge.press('Control+Shift+End')
    const ribbon = page.locator('.document-workbench').getByTestId('workbench-ribbon')
    const open = async () => {
      const item = ribbon.locator(`[data-ribbon-item="doc-${kind}"]:visible`)
      if (await item.count() === 0) {
        const more = ribbon.getByRole('button', { name: '更多', exact: true })
        if (await more.getAttribute('aria-expanded') !== 'true') await more.click()
      }
      await page.locator(`[data-ribbon-item="doc-${kind}"]:visible .ribbon-split-arrow`).click()
      return page.locator('.doc-list-picker:visible')
    }
    const picker = await open(), level = picker.getByRole('combobox', { name: '更改列表级别', exact: true })
    await expect(level).toBeEnabled()
    await level.click()
    const choices = picker.locator('.ant-select-dropdown:visible')
    await expect(choices.locator('.ant-select-item-option-disabled')).toHaveCount(6)
    await choices.getByText(kind === 'numbered' ? '5 · 1.' : '5 · ■', { exact: true }).click()
    await expect.poll(async () => (await current()).blocks.map(block => block.level)).toEqual([4, 0, 4])
    const after = await current()
    expect(after.undo).toBe(before.undo + 1)
    expect(after.blocks[1]).toEqual(before.blocks[1])
    for (const index of [0, 2]) {
      expect(after.blocks[index].metadata).toEqual(before.blocks[index].metadata)
      expect(after.blocks[index].runs).toEqual(before.blocks[index].runs)
    }
    await expect.poll(markers).toEqual(kind === 'numbered' ? ['1.', '2.'] : ['■', '■'])
    await expect(bridge).toBeFocused()
    await bridge.press('Control+z')
    await expect.poll(current).toEqual(before)
    await bridge.press('Control+Shift+z')
    await expect.poll(current).toEqual(after)

    const reopened = await evaluateWorkbench(page, async ({ officeAPI, studio }) => {
      const doc = officeAPI.getActiveDocument()!, model = doc.saveModel()
      const copy = officeAPI.createDocument({ ...model, id: 'list-level-snapshot' }, { makeCurrent: false })
      const snapshot = copy.getModel().blocks
      studio.disposeUnit(copy.id)
      const bytes = await officeAPI.exportDocByUnitIdAsync(doc.id)
      const imported = bytes && await officeAPI.importDocToUnitIdAsync(bytes)
      const blocks = imported && officeAPI.getDocument(imported)?.getModel().blocks
      if (!blocks) throw new Error('The list-level DOCX did not reopen')
      return { snapshot, native: blocks.map(block => ({ text: block.runs.map(run => run.text).join(''),
        type: block.type, level: block.level, definition: block.metadata.numberingDefinition })) }
    })
    expect(reopened.snapshot).toEqual(after.blocks)
    expect(reopened.native.map(({ text, type, level }) => ({ text, type, level }))).toEqual(after.blocks.map(block => ({
      text: block.runs.map(run => run.text).join(''), type: block.type, level: block.level,
    })))
    for (const index of [0, 2]) {
      expect(reopened.native[index].definition).toMatchObject({ levels: [
        { ilvl: 0, text: kind === 'numbered' ? '%1.' : '●' },
        { ilvl: 1, text: kind === 'numbered' ? '%2.' : '○' },
        { ilvl: 4, text: kind === 'numbered' ? '%5.' : '■' },
      ] })
    }
  })
}

test('header nonbreaking shortcuts retain typing format, history and native DOCX content', async ({ page }) => {
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const base = officeAPI.getActiveDocument()!.getModel()
    const [paragraph] = base.blocks
    const [run] = paragraph.runs
    officeAPI.createDocument({ ...base, id: 'header-nonbreaking-shortcuts', sectionHeaderFooters: {
      first: { header: 'abCD', footer: 'Footer', firstPageHeader: '', firstPageFooter: '', evenPageHeader: '', evenPageFooter: '',
        differentFirstPage: false, differentOddEven: false, linkToPrevious: false,
        storyContent: { header: { runs: [{ ...run, id: 'left', text: 'ab', fontSize: 10, bold: true },
          { ...run, id: 'right', text: 'CD', fontSize: 20, italic: true }],
        paragraphs: [{ startOffset: 0, endOffset: 4, style: paragraph.style }] } } },
    } })
  })
  const ribbon = page.locator('.document-workbench').getByTestId('workbench-ribbon')
  await ribbon.getByRole('button', { name: '页眉和页脚', exact: true }).click()
  const bridge = page.getByRole('textbox', { name: '编辑页眉', exact: true })
  await expect(bridge).toHaveValue('abCD')
  await expect(bridge).toBeFocused()
  await bridge.evaluate((element: HTMLTextAreaElement) => {
    element.setSelectionRange(2, 2)
    element.dispatchEvent(new Event('select', { bubbles: true }))
  })
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const doc = officeAPI.getActiveDocument()!
    const input = doc.getInputState()
    if (input?.location.kind !== 'story' || input.location.range.start !== 2 || input.location.range.end !== 2) {
      throw new Error('Header typing format requires the collapsed story selection')
    }
    const blockId = doc.getModel().blocks[0].id
    const point = { blockId, offset: 0 }
    doc.executeCommand({ id: 'doc.command.format-text', story: input.location.range, patch: { fontSize: 29 } }, { anchor: point, focus: point })
    if (doc.getInputState()?.marks.fontSize !== 29) throw new Error('Header typing format was not set')
  })

  const header = () => evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const doc = officeAPI.getActiveDocument()!
    const model = doc.getModel(), { header, footer, storyContent } = model.sectionHeaderFooters!.first
    return { header, footer, blocks: model.blocks, undo: studio.editor.history.units[doc.id]?.undo.length ?? 0,
      sizes: storyContent?.header?.runs.flatMap(run => [...run.text].filter(char => char === '\u00a0' || char === '\u2011').map(() => run.fontSize)) }
  })
  const before = await header()
  await expect(bridge).toBeFocused()
  await bridge.press('Control+Shift+Space')
  await expect.poll(header).toEqual({ ...before, header: 'ab\u00a0CD', undo: before.undo + 1, sizes: [29] })
  await page.keyboard.press('Control+Shift+Minus')
  const after = { ...before, header: 'ab\u00a0\u2011CD', undo: before.undo + 2, sizes: [29, 29] }
  await expect.poll(header).toEqual(after)
  await page.keyboard.press('Control+z')
  await expect.poll(header).toEqual({ ...before, header: 'ab\u00a0CD', undo: before.undo + 1, sizes: [29] })
  await page.keyboard.press('Control+y')
  await expect.poll(header).toEqual(after)

  const reopened = await evaluateWorkbench(page, async ({ officeAPI, studio }) => {
    const source = officeAPI.getActiveDocument()!
    const draft = source.saveModel()
    const snapshotId = 'header-nonbreaking-snapshot'
    const restored = officeAPI.createDocument({ ...draft, id: snapshotId }, { makeCurrent: false }).getModel()
    const snapshotContent = { blocks: restored.blocks, sections: restored.sectionHeaderFooters }
    studio.disposeUnit(snapshotId)
    const file = await officeAPI.exportDocByUnitIdAsync(source.id)
    const target = file && await officeAPI.importDocToUnitIdAsync(file)
    const first = target && officeAPI.getDocument(target)?.getModel().sectionHeaderFooters?.first
    if (!first) throw new Error('The exported DOCX did not reopen with its section header')
    return { snapshotContent, originalSections: draft.sectionHeaderFooters,
      native: { header: first.header, footer: first.footer,
        sizes: first.storyContent?.header?.runs.flatMap(run => [...run.text].filter(char => char === '\u00a0' || char === '\u2011').map(() => run.fontSize)) } }
  })
  expect(reopened.snapshotContent).toEqual({ blocks: after.blocks, sections: reopened.originalSections })
  expect(reopened.native).toEqual({ header: after.header, footer: after.footer, sizes: after.sizes })
})

test('recent paste choices replace formatting in the same Canvas undo entry', async ({ page }) => {
  const bridge = page.getByLabel('文档文字输入')
  await bridge.focus()
  await bridge.evaluate(element => {
    const clipboardData = new DataTransfer()
    clipboardData.setData('text/plain', '粘贴样式📋')
    clipboardData.setData('text/html', '<p><span style="font-family: Georgia">粘贴样式📋</span></p>')
    element.dispatchEvent(new ClipboardEvent('paste', { bubbles: true, cancelable: true, clipboardData }))
  })
  await expect.poll(async () => (await snapshot(page)).fontFamilies).toContain('Georgia')
  await page.getByRole('button', { name: '粘贴选项', exact: true }).click()
  await page.getByRole('menuitem', { name: '仅保留文本', exact: true }).click()
  await expect.poll(async () => (await snapshot(page)).fontFamilies).not.toContain('Georgia')
  await expect(bridge).toBeFocused()
  await bridge.press('Control+Z')
  await expect.poll(async () => (await snapshot(page)).text).toBe('')
  await page.getByTestId('workbench-ribbon').getByRole('button', { name: '重做', exact: true }).click()
  await expect.poll(async () => (await snapshot(page)).text).toBe('粘贴样式📋')
  expect((await snapshot(page)).fontFamilies).not.toContain('Georgia')
})

test('Escape from the open paste menu dismisses it and returns keyboard input without changing history', async ({ page }) => {
  const bridge = page.getByLabel('文档文字输入'), options = page.getByRole('button', { name: '粘贴选项', exact: true })
  const undoDepth = () => evaluateWorkbench(page, ({ officeAPI, studio }) => studio.editor.history.units[officeAPI.getActiveDocument()!.id]?.undo.length ?? 0)
  await bridge.focus()
  await bridge.evaluate(element => {
    const clipboardData = new DataTransfer()
    clipboardData.setData('text/plain', 'paste focus')
    clipboardData.setData('text/html', '<p><b>paste focus</b></p>')
    element.dispatchEvent(new ClipboardEvent('paste', { bubbles: true, cancelable: true, clipboardData }))
  })
  await expect(options).toBeVisible()
  const pasted = await snapshot(page), depth = await undoDepth()
  await options.press('Enter')
  const menu = page.getByRole('menu').filter({ has: page.getByRole('menuitem', { name: '仅保留文本' }) })
  await expect(menu).toBeVisible()
  await menu.press('Escape')
  await expect(menu).toBeHidden()
  await expect(options).toBeHidden()
  await expect(bridge).toBeFocused()
  expect(await snapshot(page)).toEqual(pasted)
  expect(await undoDepth()).toBe(depth)
})

test('text-first paste can switch to a retained binary source without adding another undo entry', async ({ page }) => {
  const bridge = page.getByLabel('文档文字输入'), options = page.getByRole('button', { name: '粘贴选项', exact: true })
  const undoDepth = () => evaluateWorkbench(page, ({ officeAPI, studio }) => studio.editor.history.units[officeAPI.getActiveDocument()!.id]?.undo.length ?? 0)
  const before = await snapshot(page), depth = await undoDepth()
  await bridge.focus()
  await bridge.evaluate(async element => {
    const canvas = document.createElement('canvas')
    canvas.width = 4; canvas.height = 3
    const context = canvas.getContext('2d')!
    context.fillStyle = '#2477ca'; context.fillRect(0, 0, 4, 3)
    const png = await new Promise<Blob>((resolve, reject) => canvas.toBlob(value => value ? resolve(value) : reject(new Error('render fixture')), 'image/png'))
    const clipboardData = new DataTransfer()
    clipboardData.setData('text/plain', 'picture alternative')
    clipboardData.setData('text/html', '<meta charset="utf-8">')
    clipboardData.items.add(new File([png], 'picture.png', { type: 'image/png' }))
    element.dispatchEvent(new KeyboardEvent('keydown', { key: 'v', code: 'KeyV', ctrlKey: true, shiftKey: true, bubbles: true, cancelable: true }))
    element.dispatchEvent(new ClipboardEvent('paste', { bubbles: true, cancelable: true, clipboardData }))
  })
  await expect.poll(async () => (await snapshot(page)).text).toBe('picture alternative')
  expect((await snapshot(page)).hasPng).toBe(false)
  await expect(options).toBeVisible()
  await options.click()
  await page.getByRole('menuitem', { name: '保留源格式', exact: true }).click()
  await expect.poll(async () => (await snapshot(page)).hasPng).toBe(true)
  await expect(bridge).toBeFocused()
  expect(await undoDepth()).toBe(depth + 1)
  await bridge.press('Control+Z')
  await expect.poll(() => snapshot(page)).toEqual(before)
  await bridge.press('Control+Shift+Z')
  await expect.poll(async () => (await snapshot(page)).hasPng).toBe(true)
})

test('authored paragraph tab positions save as editable native DOCX stops', async ({ page }) => {
  const result = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const document = officeAPI.getActiveDocument()!, paragraph = document.getParagraphs()[0]
    const text = 'Tabs\t1\t2'
    if (!paragraph?.setText(text) || !paragraph.setStyle({ tabStops: [
      { offset: 96, alignment: 3, leader: 2 }, { offset: 170, alignment: 2, leader: 4 },
    ] })) throw new Error('The document paragraph was not editable')
    const file = await officeAPI.exportDocByUnitIdAsync(document.id)
    const id = file && await officeAPI.importDocToUnitIdAsync(file)
    const reopened = id && officeAPI.getDocument(id)
    if (!reopened) throw new Error('The authored document could not reopen from DOCX')
    const block = reopened.getModel().blocks.find(item => item.runs.map(run => run.text).join('') === text)
    if (!block) throw new Error('The reopened document lost its inline tabs')
    const source = block.metadata.source as { details?: { officeParagraphTabs?: { stops?: unknown[] } } } | undefined
    return source?.details?.officeParagraphTabs?.stops
  })
  expect(result).toEqual(expect.arrayContaining([
    { positionTwips: 1440, alignment: 'end', leader: 'dot' },
    { positionTwips: 2550, alignment: 'center', leader: 'underscore' },
  ]))
})

test('a rejected change of paste mode dismisses the choice and preserves the original undo entry', async ({ page }) => {
  const bridge = page.getByLabel('文档文字输入'), options = page.getByRole('button', { name: '粘贴选项', exact: true })
  await bridge.focus()
  await bridge.evaluate(element => {
    const clipboardData = new DataTransfer()
    clipboardData.setData('text/plain', '原格式')
    clipboardData.setData('text/html', '<p><span style="font-family: Georgia">原格式</span></p>')
    element.dispatchEvent(new ClipboardEvent('paste', { bubbles: true, cancelable: true, clipboardData }))
  })
  await expect(options).toBeVisible()
  const pasted = await snapshot(page)
  expect(pasted.fontFamilies).toContain('Georgia')
  await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    studio.acquireCommandLock(['doc.command.change-paste-mode'], { id: 'draft-mode-lock', message: '粘贴模式已锁定' }, { unitId: officeAPI.getActiveDocument()!.id })
  })
  await options.click()
  await page.getByRole('menuitem', { name: '仅保留文本', exact: true }).click()
  await expect(options).toBeHidden()
  expect(await snapshot(page)).toEqual(pasted)
  await bridge.press('Control+z')
  await expect.poll(async () => (await snapshot(page)).text).toBe('')
})

test('header paragraph settings retain the other paragraph and replay their own history', async ({ page }) => {
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const base = officeAPI.getActiveDocument()!.getModel(), [paragraph] = base.blocks
    const first = 'Header paragraph', second = 'Following paragraph', header = `${first}\n${second}`
    officeAPI.createDocument({ ...base, id: 'header-paragraph-settings', sectionHeaderFooters: {
      first: { header, footer: 'Kept footer', firstPageHeader: '', firstPageFooter: '', evenPageHeader: '', evenPageFooter: '',
        differentFirstPage: false, differentOddEven: false, linkToPrevious: false,
        storyContent: { header: { runs: [{ ...paragraph.runs[0], id: 'header-prose', text: header }], paragraphs: [
          { startOffset: 0, endOffset: first.length, style: paragraph.style },
          { startOffset: first.length + 1, endOffset: header.length, style: { ...paragraph.style, align: 'right' } },
        ] } } },
    } })
  })
  const ribbon = page.locator('.document-workbench').getByTestId('workbench-ribbon')
  await ribbon.getByRole('button', { name: '页眉和页脚', exact: true }).click()
  const header = page.getByRole('textbox', { name: '编辑页眉', exact: true })
  await expect(header).toBeFocused()
  await header.evaluate((element: HTMLTextAreaElement) => {
    element.setSelectionRange(0, 6)
    element.dispatchEvent(new Event('select', { bubbles: true }))
  })
  const read = () => evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const doc = officeAPI.getActiveDocument()!, model = doc.getModel(), first = model.sectionHeaderFooters!.first
    return { blocks: model.blocks, header: first.header, footer: first.footer,
      styles: first.storyContent?.header?.paragraphs.map(paragraph => paragraph.style),
      undo: studio.editor.history.units[doc.id]?.undo.length ?? 0 }
  })
  const before = await read()
  const headerPoint = () => page.locator('.document-scroll').evaluate(scroll => {
    let component = scroll.__vueParentComponent
    while (component && component.type?.__name !== 'DocumentWorkbench') component = component.parent
    const state = component?.setupState as { canvasRef?: { getLayout(): DocumentLayout }; zoom?: number } | undefined
    const layout = state?.canvasRef?.getLayout()
    const line = layout?.pageHeaderFooters[0]?.headerLayoutLines[0]
    const glyph = line?.glyphs[1]
    if (!layout || !line || !glyph) return undefined
    const scale = (state?.zoom ?? 100) / 100
    const { x, y } = scroll.getBoundingClientRect(), center = Math.max(0, (scroll.clientWidth - layout.width * scale) / 2)
    return { x: x + center - scroll.scrollLeft + (glyph.x + glyph.width / 2) * scale,
      y: y - scroll.scrollTop + (line.y + line.height / 2) * scale }
  })
  await expect.poll(headerPoint).toBeDefined()
  const point = (await headerPoint())!
  await page.mouse.click(point.x, point.y, { button: 'right' })
  await page.getByRole('menuitem', { name: '段落设置', exact: true }).click()
  const panel = page.locator('[data-document-paragraph-settings]')
  await panel.getByRole('checkbox', { name: '自动段前间距', exact: true }).check()
  await expect(panel.getByRole('spinbutton', { name: '段前 (px)', exact: true })).toBeDisabled()
  await expect.poll(read).toEqual({ ...before, undo: before.undo + 1,
    styles: [{ ...before.styles![0], beforeAutoSpacing: true }, before.styles![1]] })
  await panel.getByRole('checkbox', { name: '不在相同样式的段落间添加间距', exact: true }).check()
  const after = { ...before, undo: before.undo + 2,
    styles: [{ ...before.styles![0], beforeAutoSpacing: true, contextualSpacing: true }, before.styles![1]] }
  await expect.poll(read).toEqual(after)

  await panel.getByRole('button', { name: '关闭段落设置', exact: true }).click()
  await expect(header).toBeFocused()
  await header.press('Control+z')
  await expect.poll(read).toEqual({ ...before, undo: before.undo + 1,
    styles: [{ ...before.styles![0], beforeAutoSpacing: true }, before.styles![1]] })
  await header.press('Control+Shift+z')
  await expect.poll(read).toEqual(after)

  const reopened = await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const source = officeAPI.getActiveDocument()!, id = 'header-paragraph-settings-reopened'
    const copy = officeAPI.createDocument({ ...source.saveModel(), id }, { makeCurrent: false })
    try {
      const first = copy.getModel().sectionHeaderFooters!.first
      return { header: first.header, footer: first.footer, styles: first.storyContent?.header?.paragraphs.map(paragraph => paragraph.style) }
    } finally { studio.disposeUnit(id) }
  })
  expect(reopened).toEqual({ header: after.header, footer: after.footer, styles: after.styles })
})

test('Canvas clipboard accepts a binary image and the image is part of content history', async ({ page }) => {
  const bridge = page.getByLabel('文档文字输入')
  await bridge.focus()
  await bridge.evaluate(async element => {
    const canvas = document.createElement('canvas')
    canvas.width = 4; canvas.height = 3
    const context = canvas.getContext('2d')!
    context.fillStyle = 'red'; context.fillRect(0, 0, 4, 3)
    const png = await new Promise<Blob>((resolve, reject) => canvas.toBlob(value => value ? resolve(value) : reject(new Error('render fixture')), 'image/png'))
    const clipboardData = new DataTransfer()
    clipboardData.items.add(new File([png], 'picture.png', { type: 'image/png' }))
    element.dispatchEvent(new ClipboardEvent('paste', { bubbles: true, cancelable: true, clipboardData }))
  })
  await expect.poll(async () => (await snapshot(page)).hasPng).toBe(true)
  await bridge.press('Control+Z')
  await expect.poll(async () => (await snapshot(page)).hasPng).toBe(false)
  await page.getByTestId('workbench-ribbon').getByRole('button', { name: '重做', exact: true }).click()
  await expect.poll(async () => (await snapshot(page)).hasPng).toBe(true)
})

test('document context menus group paragraph and table actions and preserve table insertion history', async ({ page }) => {
  let paragraphPoint: { x: number; y: number } | undefined
  await expect.poll(async () => {
    paragraphPoint = await page.evaluate(() => {
    const root = document.querySelector<HTMLElement>('.document-workbench')
    let component = root?.__vueParentComponent
    while (component && component.type?.__name !== 'DocumentWorkbench') component = component.parent
    const state = component?.setupState as { canvasRef?: { getLayout?: () => { width: number; lines: Array<{ x: number; y: number; height: number }> } } }
    const layout = state.canvasRef?.getLayout?.(), viewport = document.querySelector<HTMLElement>('.document-scroll')
    const line = layout?.lines[0]
    if (!layout || !viewport || !line) return undefined
    const bounds = viewport.getBoundingClientRect(), centeredOffset = Math.max(0, (viewport.clientWidth - layout.width) / 2)
    return { x: bounds.left + centeredOffset + line.x + 2 - viewport.scrollLeft,
      y: bounds.top + line.y + line.height / 2 - viewport.scrollTop }
    })
    return paragraphPoint
  }).toBeDefined()
  if (!paragraphPoint) throw new Error('Document paragraph is not present in the current layout')
  await page.mouse.click(paragraphPoint.x, paragraphPoint.y, { button: 'right' })
  const menu = page.locator('.document-context-menu:visible')
  await expect(menu).toBeVisible()
  await expect(menu.getByRole('menuitem')).toContainText(['复制', '剪切', '粘贴', '选择性粘贴', '删除', '段落设置', '分节设置'])
  await expect(menu.getByRole('separator')).toHaveCount(2)
  await page.keyboard.press('Escape')
  await expect(menu).toBeHidden()
  await expect(page.getByLabel('文档文字输入')).toBeFocused()

  await page.getByTestId('workbench-ribbon').getByRole('tab', { name: '插入', exact: true }).click()
  await page.getByTestId('workbench-ribbon').getByRole('button', { name: '表格', exact: true }).click()
  await page.locator('[data-document-table-picker]:visible').getByRole('button', { name: '扩展插入选项', exact: true }).click()
  const dialog = page.locator('.ant-modal')
  await expect(dialog).toBeVisible()
  await dialog.getByRole('spinbutton').nth(0).fill('2')
  await dialog.getByRole('spinbutton').nth(1).fill('3')
  await dialog.getByRole('button', { name: /插\s*入/ }).click()
  await expect(dialog).toBeHidden()
  await expect.poll(async () => (await snapshot(page)).blocks).toContain('table')
  const table = page.getByRole('region', { name: '文档画布编辑区', exact: true })
  const tableBounds = await table.boundingBox()
  if (!tableBounds) throw new Error('Document canvas is not visible')
  let tablePoint: { x: number; y: number } | undefined
  await expect.poll(async () => {
    tablePoint = await page.evaluate(() => {
    const root = document.querySelector<HTMLElement>('.document-workbench')
    let component = root?.__vueParentComponent
    while (component && component.type?.__name !== 'DocumentWorkbench') component = component.parent
    const state = component?.setupState as { canvasRef?: { getLayout?: () => { width: number; cells: Array<{ x: number; y: number; width: number; height: number; target: { blockId: string } }> } } }
    const canvas = state.canvasRef
    const layout = canvas?.getLayout?.()
    const table = document.querySelector<HTMLElement>('.document-scroll')
    if (!layout || !table) return undefined
    const viewport = table.getBoundingClientRect()
    const firstCell = layout.cells[0]
    if (!firstCell || layout.cells.length !== 6) return undefined
    const zoom = 1
    const centeredOffset = Math.max(0, (table.clientWidth - layout.width * zoom) / 2)
    const point = {
      x: viewport.left + centeredOffset + (firstCell.x + firstCell.width / 2) * zoom - table.scrollLeft,
      y: viewport.top + firstCell.y + firstCell.height / 2 - table.scrollTop,
    }
    return point
    })
    return tablePoint
  }).toBeDefined()
  if (!tablePoint) throw new Error('Inserted table cell is not present in the document layout')
  await page.mouse.click(tablePoint.x, tablePoint.y, { button: 'right' })
  await expect(menu).toBeVisible()
  await expect(menu.getByRole('menuitem')).toContainText(['复制', '清除文本内容', '插入', '删除'])
  await expect(menu.getByRole('menuitem', { name: '段落设置', exact: true })).toHaveCount(0)
  await menu.getByRole('menuitem').filter({ hasText: /^插入$/ }).hover()
  await expect(menu.getByRole('menuitem', { name: '在上方插入行', exact: true })).toBeVisible()
  await page.keyboard.press('Escape')
  await expect(menu).toBeHidden()
  await page.getByLabel('文档文字输入').press('Control+Z')
  await expect.poll(async () => (await snapshot(page)).blocks).not.toContain('table')
})

test('continuous columns reflow image sizing, undo and native DOCX reopening', async ({ page }) => {
  const source = JSON.parse(readFileSync(new URL('../fixtures/docs/continuous-object-columns.office.json', import.meta.url), 'utf8')) as DocumentModel
  await evaluateWorkbench(page, ({ officeAPI }, input) => { officeAPI.createDocument(input) }, source)

  const geometry = () => continuousColumnGeometry(page)
  await expect.poll(async () => (await geometry())?.images.map(image => image.alt).sort()).toEqual(['Flow image', 'Nested image'])
  const before = (await geometry())!
  expect(before.pageSections).toEqual([2])
  expect(before.nextSectionTop).toBe(before.sectionBottom)
  expect(before.cells).toBeGreaterThan(0)
  expect(before.containers).toContain('columns')
  const flow = before.images.find(image => image.alt === 'Flow image')!
  const point = await page.locator('.document-scroll').evaluate((scroll, { image, layoutWidth }) => {
    const bounds = scroll.getBoundingClientRect(), center = Math.max(0, (scroll.clientWidth - layoutWidth) / 2)
    return { x: bounds.left + center - scroll.scrollLeft + image.x + image.width / 2,
      y: bounds.top - scroll.scrollTop + image.y + image.height / 2 }
  }, { image: flow, layoutWidth: before.layoutWidth })
  await page.mouse.click(point.x, point.y)
  await expect(page.getByRole('toolbar', { name: '图片操作', exact: true })).toBeVisible()
  const depth = await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const doc = officeAPI.getActiveDocument()!
    const image = doc.getImages().find(candidate => candidate.getImage()?.alt === 'Flow image')
    if (!image) throw new Error('Flow image missing from current document')
    const depth = studio.editor.history.units[doc.id]?.undo.length ?? 0
    if (!image.setSize(90, 100) || studio.editor.history.units[doc.id].undo.length !== depth + 1) throw new Error('Expected one image resize history entry')
    return depth
  })
  await expect.poll(async () => (await geometry())?.images.find(image => image.alt === 'Flow image')?.height).toBe(100)
  const changed = (await geometry())!
  expect(changed.nextSectionTop).toBe(changed.sectionBottom)
  expect(changed.text).toBe(before.text)
  await evaluateWorkbench(page, ({ officeAPI, studio }, expected) => {
    const doc = officeAPI.getActiveDocument()!; doc.undo()
    if (studio.editor.history.units[doc.id].undo.length !== expected) throw new Error('Resize undo did not restore content history')
  }, depth)
  await expect.poll(geometry).toEqual(before)
  await evaluateWorkbench(page, ({ officeAPI }) => { officeAPI.getActiveDocument()!.redo() })
  await expect.poll(geometry).toEqual(changed)

  const imported = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const doc = officeAPI.getActiveDocument()!
    const file = await officeAPI.exportDocByUnitIdAsync(doc.id)
    if (!file) throw new Error('Missing DOCX export')
    const id = await officeAPI.importDocToUnitIdAsync(file)
    const model = id && officeAPI.getDocument(id)?.getModel()
    if (!id || !model) throw new Error('DOCX did not reopen')
    return { id, breaks: model.blocks.flatMap(block => block.sectionBreak?.type ?? []), columns: model.sectionSetup?.columnProperties }
  })
  expect(imported).toMatchObject({ breaks: ['continuous'], columns: [{ width: 100, paddingEnd: 20 }, { width: 240, paddingEnd: 0 }] })
  await expect(page.getByText('第 1 页，共 1 页', { exact: true })).toBeVisible({ timeout: 25_000 })
  await expect.poll(async () => (await geometry())?.id).toBe(imported.id)
  await expect.poll(async () => (await geometry())?.pageSections).toEqual([2])
  await expect.poll(async () => (await geometry())?.images.map(image => image.alt).sort()).toEqual(['Flow image', 'Nested image'])
  const reopened = (await geometry())!
  expect(reopened.images.find(image => image.alt === 'Flow image')?.height).toBeCloseTo(100, 1)
  expect(reopened.text).toContain('Table content')
  expect(reopened.text).toContain('Group text')
  expect(reopened.cells).toBeGreaterThan(0)
  expect(reopened.containers).toContain('columns')
  expect(reopened.nextSectionTop).toBe(reopened.sectionBottom)
})

function continuousColumnGeometry(page: Page) {
  return page.evaluate(() => {
    let component = document.querySelector<HTMLElement>('.document-workbench')?.__vueParentComponent
    while (component && component.type?.__name !== 'DocumentWorkbench') component = component.parent
    const state = component?.setupState as { model: DocumentModel; footerLayoutPublication?: { complete: boolean; source: DocumentModel; layout?: DocumentLayout } } | undefined
    const publication = state?.footerLayoutPublication, layout = publication?.layout
    if (!layout || !publication?.complete || publication.source !== state?.model) return null
    const [first, next] = layout.pages[0]?.sections ?? []
    return { id: state.model.id, layoutWidth: layout.width, pageSections: layout.pages.map(page => page.sections.length),
      sectionBottom: first ? first.y + first.usedHeight : undefined, nextSectionTop: next?.y,
      text: layout.lines.flatMap(line => line.glyphs).map(glyph => glyph.text).join(''), cells: layout.cells.length,
      containers: layout.containers?.map(container => container.kind) ?? [],
      images: layout.images.map(image => ({ alt: image.alt, x: image.x, y: image.y, width: image.width, height: image.height })) }
  })
}

test('a legacy document file restores unequal columns before Canvas input and snapshot reopening', async ({ page }) => {
  await page.locator('.file-picker-host input[type=file]').setInputFiles({ name: 'legacy-section.office.json', mimeType: 'application/json',
    buffer: readFileSync(new URL('../fixtures/docs/legacy-section-snapshot.json', import.meta.url)) })
  const current = () => evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const doc = officeAPI.getActiveDocument()!, model = doc.getModel(), unit = studio.editor.history.units[doc.id]
    return { id: doc.id, status: model.metadata?.geometryStatus, columns: model.sectionSetup?.columnProperties,
      undo: unit?.undo.length ?? 0, redo: unit?.redo.length ?? 0, dirty: studio.editor.history.isDirty(doc.id),
      text: model.blocks[0].runs.map(run => run.text).join('') }
  })
  const widths = [{ width: 100, paddingEnd: 20 }, { width: 240, paddingEnd: 0 }]
  await expect.poll(current).toMatchObject({ status: 'native-section-geometry', columns: widths, undo: 0, redo: 0, dirty: false })
  const before = await current()
  await page.waitForFunction(id => {
    let component = document.querySelector<HTMLElement>('.document-workbench')?.__vueParentComponent
    while (component && component.type?.__name !== 'DocumentWorkbench') component = component.parent
    const publication = component?.setupState.footerLayoutPublication as { complete: boolean; source: DocumentModel; layout?: DocumentLayout } | undefined
    return publication?.complete && publication.source.id === id && publication.layout?.lines.some(line => line.column === 1 && line.glyphs.length > 0)
  }, before.id)
  const point = await page.locator('.document-scroll').evaluate((scroll, id) => {
    let component = scroll.__vueParentComponent
    while (component && component.type?.__name !== 'DocumentWorkbench') component = component.parent
    const publication = component?.setupState.footerLayoutPublication as { complete: boolean; source: DocumentModel; layout?: DocumentLayout } | undefined
    const layout = publication?.complete && publication.source.id === id && publication.layout
    if (!layout) throw new Error('The prepared legacy model has no current Canvas layout')
    const line = layout.lines.find(line => line.column === 1 && line.glyphs.length > 0)
    if (!line) throw new Error('Expected editable text in the second column')
    const [glyph] = line.glyphs, bounds = scroll.getBoundingClientRect(), center = Math.max(0, (scroll.clientWidth - layout.width) / 2)
    scroll.scrollTop = Math.max(0, line.y - 70)
    return { x: bounds.left + center - scroll.scrollLeft + glyph.x + Math.min(glyph.width / 4, 1),
      y: bounds.top - scroll.scrollTop + line.y + line.height / 2, offset: glyph.offset }
  }, before.id)
  const bridge = page.getByRole('textbox', { name: '文档文字输入', exact: true })
  await page.mouse.click(point.x, point.y)
  await expect(bridge).toBeFocused()
  await page.keyboard.insertText('迁移😀')
  const edited = before.text.slice(0, point.offset) + '迁移😀' + before.text.slice(point.offset)
  await expect.poll(current).toMatchObject({ text: edited, undo: 1, dirty: true })
  await bridge.press('Control+z')
  await expect.poll(current).toMatchObject({ text: before.text, undo: 0, redo: 1, dirty: false })
  await bridge.press('Control+Shift+z')
  await expect.poll(current).toMatchObject({ text: edited, undo: 1, redo: 0, dirty: true })
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const source = officeAPI.getActiveDocument()!
    officeAPI.createDocument({ ...source.saveModel(), id: 'restored-legacy-section-copy' })
  })
  await expect.poll(current).toMatchObject({ id: 'restored-legacy-section-copy', text: edited, columns: widths, undo: 0, redo: 0, dirty: false })
})


test('Canvas direct-space list and heading shortcuts, and empty-list Enter use real paragraph commands', async ({ page }) => {
  const bridge = page.locator('.document-input-bridge')
  await bridge.focus()
  await bridge.pressSequentially('1.')
  await bridge.press('Space')
  await expect.poll(async () => { const result = await snapshot(page); return [result.blocks, result.text] }).toEqual([['numbered'], ''])
  await bridge.press('Control+z')
  await expect.poll(async () => { const result = await snapshot(page); return [result.blocks, result.text] }).toEqual([['paragraph'], '1.'])
  await bridge.press('Control+Shift+z')
  await expect.poll(async () => (await snapshot(page)).blocks).toEqual(['numbered'])
  await bridge.pressSequentially('Item')
  await bridge.press('Enter')
  await expect.poll(async () => (await snapshot(page)).blocks).toEqual(['numbered', 'numbered'])
  await bridge.press('Enter')
  await expect.poll(async () => (await snapshot(page)).blocks).toEqual(['numbered', 'paragraph'])
  await bridge.pressSequentially('##')
  await bridge.press('Space')
  await bridge.pressSequentially('Heading')
  await expect.poll(async () => { const result = await snapshot(page); return [result.blocks, result.text] }).toEqual([['numbered', 'heading'], 'ItemHeading'])
})


// Draft for unified verification: use the real workbench input, command history and snapshot API.
test('Canvas revisions persist and decisions are one undoable edit', async ({ page }) => {
  const bridge = page.getByLabel('文档文字输入')
  await bridge.focus()
  await page.keyboard.insertText('Base')
  await expect.poll(async () => (await snapshot(page)).text).toBe('Base')
  await bridge.press('Control+Home')

  const ribbon = page.getByTestId('workbench-ribbon')
  await ribbon.getByRole('tab', { name: '协作', exact: true }).click()
  await ribbon.getByRole('button', { name: '跟踪更改选项', exact: true }).click()
  await page.getByRole('menuitem', { name: '为所有人开启', exact: true }).click()
  await bridge.focus()
  await page.keyboard.insertText('新增🙂')
  await expect.poll(async () => (await snapshot(page)).text).toBe('新增🙂Base')
  await ribbon.getByRole('button', { name: '下一处', exact: true }).click()
  const panel = page.getByRole('dialog', { name: '审阅修订' })
  const change = panel.getByRole('listitem').filter({ hasText: '新增🙂' })
  await expect(change.getByRole('button', { name: /^定\s*位$/ })).toHaveClass(/ant-btn-primary/)
  await change.getByRole('button', { name: /^拒\s*绝$/ }).click()
  await expect.poll(async () => (await snapshot(page)).text).toBe('Base')
  await expect(change).toHaveCount(0)
  await bridge.focus()
  await bridge.press('Control+Z')
  await expect.poll(async () => (await snapshot(page)).text).toBe('新增🙂Base')
  await expect(change).toHaveCount(1)

  const reloaded = await page.evaluate(() => {
    const root = document.querySelector<HTMLElement>('.document-workbench')
    let component = root?.__vueParentComponent
    while (component && component.type?.__name !== 'DocumentWorkbench') component = component.parent
    type Api = import('../../packages/office-studio/src/api/facade').FDocument
    type Studio = import('../../packages/office-studio/src/api/office-studio').OfficeStudio
    type Review = import('../../packages/office-studio/src/features/document/services/document-review').DocumentReviewState
    const api = component?.setupState.liveDocumentApi as Api | undefined
    const studio = component?.props.studio as Studio | undefined
    if (!api || !studio) throw new Error('Workbench with the shared document API is required')
    const data = JSON.parse(JSON.stringify(api.save())) as ReturnType<Api['save']>
    const unit = studio.createDocument({ ...data, id: 'document-review-reopened' }, false)
    const state: Review = studio.executeCommandSync('doc.operation.review-state', { unitId: unit.id! })
    return { tracking: state.tracking, text: unit.blocks.flatMap(block => block.runs.map(run => run.text)).join(''),
      changes: state.items.map(item => [item.kind, item.text, item.selection.anchor.offset, item.selection.focus.offset]) }
  })
  expect(reloaded).toEqual({ tracking: true, text: '新增🙂Base', changes: [['insertion', '新增🙂', 0, 4]] })
  await bridge.focus()
  await bridge.press('Control+Y')
  await expect.poll(async () => (await snapshot(page)).text).toBe('Base')
  await expect(change).toHaveCount(0)
})

// Draft: exercise the public DOCX worker conversion, the Canvas input bridge,
// revision commands, content history, and the native lock after a second import.
test('DOCX review-only protection tracks Canvas typing and survives saving and reopening', async ({ page }) => {
  const bridge = page.getByLabel('文档文字输入')
  await bridge.focus()
  await page.keyboard.insertText('Old text')
  await expect.poll(async () => (await snapshot(page)).text).toBe('Old text')

  const imported = await evaluateWorkbench(page, async ({ officeAPI: office }) => {
    type Studio = import('../../packages/office-studio/src/api/office-studio').OfficeStudio
    const root = document.querySelector<HTMLElement>('.document-workbench')
    let component = root?.__vueParentComponent
    while (component && component.type?.__name !== 'DocumentWorkbench') component = component.parent
    const studio = component?.props.studio as Studio | undefined
    if (!studio) throw new Error('The document workbench is required')
    const source = studio.getDocumentModel(studio.activeDocumentId)
    if (!source) throw new Error('The fixture document is missing')
    const bytes = await office.exportDocBySnapshotAsync({ ...source, name: 'review-only-source', metadata: { ...source.metadata,
      documentReviewProtection: { edit: 'trackedChanges', enforcement: '1', cryptAlgorithmSid: '14', cryptSpinCount: '4',
        salt: 'AAECAwQFBgcICQoLDA0ODw==', hash: 'wtvoDNux5SBVx6GMKd1efNVkaPqWxoK+ZDkep7XLp71/9uhk5007vB1zzxdmK2vg+eQEebLsWlnNTj1BPXJHGg==' },
    } })
    if (!bytes) throw new Error('Expected native DOCX bytes')
    const id = await office.importDocToUnitIdAsync(bytes)
    const doc = id && office.getDocument(id)
    if (!doc) throw new Error('The protected DOCX did not import')
    const review = doc.getReviewState()
    return { tracking: review.tracking, global: review.globalTracking, protection: review.nativeProtection }
  })
  expect(imported).toEqual({ tracking: true, global: false, protection: { mode: 'trackedChanges', enforced: true, reviewOnly: true, passwordRequired: true } })

  await bridge.focus()
  await bridge.press('Control+Home')
  await page.keyboard.insertText('新🙂')
  await expect.poll(async () => (await snapshot(page)).text).toBe('新🙂Old text')
  await bridge.press('Control+Z')
  await expect.poll(async () => (await snapshot(page)).text).toBe('Old text')
  await bridge.press('Control+Y')
  await expect.poll(async () => (await snapshot(page)).text).toBe('新🙂Old text')

  const reopened = await evaluateWorkbench(page, async ({ officeAPI: office }) => {
    type Studio = import('../../packages/office-studio/src/api/office-studio').OfficeStudio
    const root = document.querySelector<HTMLElement>('.document-workbench')
    let component = root?.__vueParentComponent
    while (component && component.type?.__name !== 'DocumentWorkbench') component = component.parent
    const studio = component?.props.studio as Studio | undefined
    if (!studio) throw new Error('The document workbench is required')
    const doc = office.getActiveDocument()
    if (!doc) throw new Error('The imported document is missing')
    const denied = (action: () => unknown) => { try { action(); return false } catch { return true } }
    const checks = [denied(() => doc.setLocalRevisionTracking(false)), denied(() => doc.setRevisionTracking(false)),
      denied(() => doc.resolveRevisions('accept', { all: true })), denied(() => doc.resolveRevisions('reject', { all: true }))]
    const output = await office.exportDocByUnitIdAsync(studio.activeDocumentId)
    if (!output) throw new Error('The edit did not export to DOCX')
    const id = await office.importDocToUnitIdAsync(output), reloaded = id && office.getDocument(id)
    if (!reloaded) throw new Error('The edited DOCX did not reopen')
    const review = reloaded.getReviewState()
    let wrongRejected = false
    try { await reloaded.setReviewProtection(false, 'wrong') } catch { wrongRejected = true }
    const remainsLocked = reloaded.getReviewState().nativeProtection.reviewOnly
    const unlocked = await reloaded.setReviewProtection(false, 'password')
    const accepted = reloaded.resolveRevisions('accept', { all: true }).resolved.length
    return { checks, wrongRejected, remainsLocked, unlocked, accepted, mode: review.nativeProtection, tracking: review.tracking,
      items: review.items.map(item => [item.kind, item.text, item.selection.anchor.offset, item.selection.focus.offset, item.editable]) }
  })
  expect(reopened).toEqual({ checks: [true, true, true, true], wrongRejected: true, remainsLocked: true, unlocked: true, accepted: 1,
    mode: { mode: 'trackedChanges', enforced: true, reviewOnly: true, passwordRequired: true }, tracking: true,
    items: [['insertion', '新🙂', 0, 3, false]] })
})
