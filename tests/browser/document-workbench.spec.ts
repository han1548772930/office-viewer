import { expect, test } from '@playwright/test'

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
  await page.goto('/')
  await page.getByRole('tab', { name: '文档', exact: true }).click()
  await expect(page.locator('.document-workbench')).toBeVisible()
  await page.getByRole('textbox', { name: '文档画布编辑区' }).waitFor()
})

test('a chart data sheet is cancelled or adopted before one document transaction and reopens from DOCX', async ({ page }) => {
  const before = await page.evaluate(async () => {
    const runtime = '/src/runtime.ts'
    const { studio } = await import(/* @vite-ignore */ runtime) as typeof import('../../examples/workbench/src/runtime')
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
  await data.getByRole('button', { name: '取消', exact: true }).click()
  await expect(data).toBeHidden()
  await expect(open).toBeFocused()

  await open.click()
  await enterFormula('=1/2')
  await data.getByRole('button', { name: '采用数据', exact: true }).click()
  await expect(data).toBeHidden()
  const draftHistory = await page.evaluate(async () => {
    const runtime = '/src/runtime.ts'
    const { studio } = await import(/* @vite-ignore */ runtime) as typeof import('../../examples/workbench/src/runtime')
    return studio.editor.history.units[studio.activeDocumentId].undo.length
  })
  expect(draftHistory).toBe(before.undo)
  await chart.getByRole('button', { name: '插入', exact: true }).click()
  await expect(chart).toBeHidden()

  const result = await page.evaluate(async () => {
    const runtime = '/src/runtime.ts'
    const { studio, officeAPI } = await import(/* @vite-ignore */ runtime) as typeof import('../../examples/workbench/src/runtime')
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
  await page.evaluate(async () => {
    const runtime = '/src/runtime.ts'
    const { officeAPI } = await import(/* @vite-ignore */ runtime) as typeof import('../../examples/workbench/src/runtime')
    const document = officeAPI.getActiveDocument()!
    document.setPermissionRules([{ id: 'chart-grid-denied-edit', scope: 'document', action: 'edit', effect: 'deny' }])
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

test('table insertion modal applies dimensions and Ctrl+Z removes the inserted table', async ({ page }) => {
  await page.getByTestId('workbench-ribbon').getByRole('tab', { name: '插入', exact: true }).click()
  await page.getByTestId('workbench-ribbon').getByRole('button', { name: '表格', exact: true }).click()
  await page.getByRole('menuitem', { name: '插入表格', exact: true }).click()
  const dialog = page.locator('.ant-modal')
  await expect(dialog).toBeVisible()
  await dialog.getByRole('spinbutton').nth(0).fill('2')
  await dialog.getByRole('spinbutton').nth(1).fill('3')
  await dialog.getByRole('button', { name: /插\s*入/ }).click()
  await expect(dialog).toBeHidden()
  await expect.poll(async () => (await snapshot(page)).blocks).toContain('table')
  await page.getByTestId('workbench-ribbon').getByRole('tab', { name: '开始', exact: true }).click()
  await page.getByTestId('workbench-ribbon').getByRole('button', { name: '撤销', exact: true }).click()
  await expect.poll(async () => (await snapshot(page)).blocks).not.toContain('table')
})

test('document context actions use the antdv-next menu and preserve paragraph/table groups', async ({ page }) => {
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
  const menu = page.locator('.document-context-menu .ant-menu')
  await expect(menu).toBeVisible()
  await expect(menu).toHaveAttribute('role', 'menu')
  await expect(menu.getByRole('menuitem')).toContainText(['复制', '剪切', '粘贴', '选择性粘贴', '删除', '段落设置', '分节设置'])
  await expect(menu.getByRole('separator')).toHaveCount(2)
  await page.keyboard.press('Escape')
  await expect(page.locator('.document-context-menu')).toBeHidden()
  await expect(page.getByLabel('文档文字输入')).toBeFocused()

  await page.getByTestId('workbench-ribbon').getByRole('tab', { name: '插入', exact: true }).click()
  await page.getByTestId('workbench-ribbon').getByRole('button', { name: '表格', exact: true }).click()
  await page.getByRole('menuitem', { name: '插入表格', exact: true }).click()
  const dialog = page.locator('.ant-modal')
  await expect(dialog).toBeVisible()
  await dialog.getByRole('spinbutton').nth(0).fill('2')
  await dialog.getByRole('spinbutton').nth(1).fill('2')
  await dialog.getByRole('button', { name: /插\s*入/ }).click()
  await expect(dialog).toBeHidden()
  await expect.poll(async () => (await snapshot(page)).blocks).toContain('table')
  const table = page.getByRole('textbox', { name: '文档画布编辑区' })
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
    if (!firstCell) return undefined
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
  const groupedMenu = page.locator('.document-context-menu .ant-menu')
  await expect(groupedMenu).toBeVisible()
  await expect(groupedMenu.getByRole('separator')).toHaveCount(3)
  await expect(groupedMenu.getByRole('menuitem')).toContainText(['复制', '段落设置', '在上方插入行', '删除表格'])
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

  const imported = await page.evaluate(async () => {
    type Studio = import('../../packages/office-studio/src/api/office-studio').OfficeStudio
    const root = document.querySelector<HTMLElement>('.document-workbench')
    let component = root?.__vueParentComponent
    while (component && component.type?.__name !== 'DocumentWorkbench') component = component.parent
    const studio = component?.props.studio as Studio | undefined
    if (!studio) throw new Error('The document workbench is required')
    const runtime = '/src/runtime.ts'
    const { officeAPI: office } = await import(/* @vite-ignore */ runtime) as typeof import('../../examples/workbench/src/runtime')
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

  const reopened = await page.evaluate(async () => {
    type Studio = import('../../packages/office-studio/src/api/office-studio').OfficeStudio
    const root = document.querySelector<HTMLElement>('.document-workbench')
    let component = root?.__vueParentComponent
    while (component && component.type?.__name !== 'DocumentWorkbench') component = component.parent
    const studio = component?.props.studio as Studio | undefined
    if (!studio) throw new Error('The document workbench is required')
    const runtime = '/src/runtime.ts'
    const { officeAPI: office } = await import(/* @vite-ignore */ runtime) as typeof import('../../examples/workbench/src/runtime')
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
