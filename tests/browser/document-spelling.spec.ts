import { expect, test } from '@playwright/test'

// Draft: exercises the served dictionaries, Worker, Workbench, editing history and session ignores together.
test('Word spelling suggests a real correction, replaces through undo history and ignores remaining occurrences', async ({ page }) => {
  await page.goto('/')
  await page.getByRole('tab', { name: '文档', exact: true }).click()
  const input = page.getByLabel('文档文字输入')
  await input.focus()
  await input.press('Control+A')
  await input.pressSequentially('speling speling')
  await page.getByRole('tab', { name: '协作', exact: true }).click()
  await page.getByRole('button', { name: '拼写检查', exact: true }).click()
  const panel = page.getByRole('dialog', { name: '拼写检查' })
  await expect(panel.getByText('1 / 2', { exact: true })).toBeVisible()
  await panel.getByRole('button', { name: 'spelling', exact: true }).click()
  await panel.getByRole('button', { name: '替换', exact: true }).click()
  await expect(panel.getByText('1 / 1', { exact: true })).toBeVisible()
  await page.evaluate(() => {
    const root = document.querySelector<HTMLElement>('.document-workbench')
    if (!root) throw new Error('Document workbench is missing')
    const bridge = root.querySelector<HTMLElement>('[aria-label="文档文字输入"]')
    if (!bridge) throw new Error('Document input is missing')
    bridge.focus()
  })
  await input.press('Control+z')
  await expect(panel.getByText('1 / 2', { exact: true })).toBeVisible()
  await panel.getByRole('button', { name: '忽略', exact: true }).click()
  await expect(panel.getByText('1 / 1', { exact: true })).toBeVisible()
  await panel.getByRole('button', { name: '全部忽略', exact: true }).click()
  await expect(panel.getByText('未发现拼写问题。')).toBeVisible()
})

// Draft: exercise the real Ant panel, local upload/refresh and persisted words across a workbench reload.
test('personal words persist across reload and can be removed to restore a real spelling issue', async ({ page }) => {
  const openSpelling = async () => {
    await page.getByRole('tab', { name: '文档', exact: true }).click()
    const input = page.getByLabel('文档文字输入')
    await input.focus(); await input.press('Control+A'); await input.pressSequentially('lexiquasar speling')
    await page.getByRole('tab', { name: '协作', exact: true }).click()
    await page.getByRole('button', { name: '拼写检查', exact: true }).click()
    return page.getByRole('dialog', { name: '拼写检查' })
  }
  await page.goto('/')
  let panel = await openSpelling()
  await expect(panel.getByText('1 / 2', { exact: true })).toBeVisible()
  await panel.getByRole('button', { name: '加入个人词典' }).click()
  await expect(panel.getByText('1 / 1', { exact: true })).toBeVisible()
  await panel.getByRole('button', { name: '管理个人词典' }).click()
  await panel.locator('input[type=file]').setInputFiles({ name: 'personal.dic', mimeType: 'text/plain', buffer: Buffer.from('1\nspeling\n') })
  await expect(panel.getByText('已导入 1 个新词。')).toBeVisible()
  await expect(panel.getByText('未发现拼写问题。')).toBeVisible()

  await page.reload()
  panel = await openSpelling()
  await expect(panel.getByText('未发现拼写问题。')).toBeVisible()
  await panel.getByRole('button', { name: '管理个人词典' }).click()
  await panel.getByRole('button', { name: '删除词条 lexiquasar（所有语言）' }).click()
  await expect(panel.getByText('1 / 1', { exact: true })).toBeVisible()
  await expect(panel.getByText('lexiquasar', { exact: true })).toBeVisible()
})

// Draft: the all-story panel stays open while moving the real editing selection between body and header.
test('spelling navigates from body to header and replaces only the header word', async ({ page }) => {
  await page.setViewportSize({ width: 1440, height: 900 })
  await page.goto('/')
  await page.getByRole('tab', { name: '文档', exact: true }).click()
  const input = page.getByLabel('文档文字输入'), ribbon = page.getByTestId('workbench-ribbon')
  await input.focus(); await input.press('Control+A'); await input.pressSequentially('speling')
  await ribbon.getByRole('tab', { name: '开始', exact: true }).click()
  await ribbon.getByRole('button', { name: '页眉和页脚', exact: true }).click()
  const header = page.getByRole('textbox', { name: '编辑页眉', exact: true })
  await header.fill('mispeling'); await header.press('Escape')
  await ribbon.getByRole('tab', { name: '协作', exact: true }).click()
  await ribbon.getByRole('button', { name: '拼写检查', exact: true }).click()
  const panel = page.getByRole('dialog', { name: '拼写检查' })
  await expect(panel.getByText('正文', { exact: true })).toBeVisible()
  await panel.getByRole('button', { name: '下一处' }).click()
  await expect(panel.getByText('页眉', { exact: true })).toBeVisible()
  await panel.getByLabel('替换为', { exact: true }).fill('misspelling')
  await panel.getByRole('button', { name: '替换', exact: true }).click()
  await expect(panel.getByText('1 / 1', { exact: true })).toBeVisible()
  await expect(panel.getByText('speling', { exact: true })).toBeVisible()
  await expect.poll(() => page.evaluate(async () => {
    const path = performance.getEntriesByType('resource').find(entry => new URL(entry.name).pathname === '/src/runtime.ts')?.name ?? '/src/runtime.ts'
    const { studio, officeAPI } = await import(path) as typeof import('../../examples/workbench/src/runtime')
    const model = studio.getDocumentModel(studio.activeDocumentId)
    const content = model?.sectionHeaderFooters?.first?.storyContent?.header
    return { body: officeAPI.getActiveDocument()?.getText().trim(), header: content?.blocks?.[0]?.runs.map(run => run.text).join('') }
  })).toEqual({ body: 'speling', header: 'misspelling' })
})
