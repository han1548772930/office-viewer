import { expect, test, type Page } from '@playwright/test'
import { evaluateWorkbench } from './helpers/workbench-runtime'

// Deferred real Workbench/UI drafts. Native fullscreen support is verified in the final browser queue.
declare global { interface Window { __docsViewLock?: { dispose(): void }; __docsReviewListener?: { dispose(): void } } }
const ribbon = (page: Page) => page.getByTestId('workbench-ribbon')
const input = (page: Page) => page.getByLabel('文档文字输入', { exact: true })
const fonts = (page: Page) => page.getByRole('dialog', { name: '文档字体资源', exact: true })
const review = (page: Page) => page.getByRole('dialog', { name: '审阅修订', exact: true })

async function seed(page: Page, variant: 'classic' | 'grid') {
  await evaluateWorkbench(page, ({ officeAPI }, variant) => {
    officeAPI.setRibbonType(variant)
    const document = officeAPI.getActiveDocument()!, first = document.getModel().blocks[0]!
    const point = { blockId: first.id, offset: 0 }
    document.setInputSelection({ anchor: point, focus: point })
  }, variant)
  await expect(ribbon(page)).toBeVisible()
}
async function snapshot(page: Page) {
  return evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const document = officeAPI.getActiveDocument()!
    return JSON.parse(JSON.stringify({ model: document.getModel(), undo: studio.editor.history.units[document.id]?.undo.length ?? 0 }))
  })
}
async function seedTrackedReview(page: Page) {
  await seed(page, 'grid')
  await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const document = officeAPI.getActiveDocument()!, first = document.getModel().blocks.find(block => block.type === 'paragraph')!
    document.setRevisionTracking(true)
    const point = { blockId: first.id, offset: 0 }
    document.executeCommand({ id: 'doc.command.replace-text', text: 'Tracked review text' }, { anchor: point, focus: point })
    document.setInputSelection({ anchor: point, focus: point }); studio.editor.history.clear(document.id)
  })
}

test.beforeEach(async ({ page }) => {
  await page.setViewportSize({ width: 1800, height: 1000 })
  await page.goto('/')
  await page.getByRole('tab', { name: '文档', exact: true }).click()
  await expect(page.getByRole('region', { name: '文档画布编辑区', exact: true })).toBeVisible()
})

for (const variant of ['classic', 'grid'] as const) {
  test(`${variant} Facade focus and Footer exit share one view operation without content history`, async ({ page }) => {
    await seed(page, variant)
    const before = await snapshot(page)
    expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!
      .executeWorkbenchUiCommand('doc.operation.toggle-focus', { value: true }))).toBe(true)
    await expect(ribbon(page)).toBeHidden()
    await expect(input(page)).toBeFocused()
    await page.getByRole('button', { name: '退出专注模式', exact: true }).click()
    await expect(ribbon(page)).toBeVisible()
    await expect(input(page)).toBeFocused()
    expect(await snapshot(page)).toEqual(before)
  })

  test(`${variant} outline and font resources open through public document operations`, async ({ page }) => {
    await seed(page, variant)
    const before = await snapshot(page)
    expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!
      .executeWorkbenchUiCommand('doc.operation.toggle-outline', { value: true }))).toBe(true)
    await expect(page.getByRole('navigation', { name: '文档大纲', exact: true })).toBeVisible()
    expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!
      .executeWorkbenchUiCommand('doc.operation.open-font-assets'))).toBe(true)
    await expect(fonts(page)).toBeVisible()
    await fonts(page).getByRole('button', { name: '关闭', exact: true }).click()
    await expect(fonts(page)).toBeHidden()
    await expect(input(page)).toBeFocused()
    expect(await snapshot(page)).toEqual(before)
  })

  test(`${variant} public review operation opens one drawer and closing it restores current Canvas focus`, async ({ page }) => {
    await seed(page, variant)
    const before = await snapshot(page)
    expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!
      .executeWorkbenchUiCommand('doc.operation.open-review', { action: 'open' }))).toBe(true)
    await expect(review(page)).toBeVisible()
    expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!
      .executeWorkbenchUiCommand('doc.operation.open-review'))).toBe(true)
    await expect(review(page)).toHaveCount(1)
    await review(page).getByRole('button', { name: /^(Close|关闭)$/ }).click()
    await expect(review(page)).toBeHidden(); await expect(input(page)).toBeFocused()
    expect(await snapshot(page)).toEqual(before)
  })
}

test('review opening and closing use cancellable commands and preserve content/history', async ({ page }) => {
  await seed(page, 'grid')
  const before = await snapshot(page)
  await evaluateWorkbench(page, ({ studio }) => {
    window.__docsReviewListener = studio.events.addEvent('BeforeCommandExecute', event => {
      if (event.id === 'doc.operation.open-review') event.cancel = true
    })
  })
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.executeWorkbenchUiCommand('doc.operation.open-review'))).toBe(false)
  await ribbon(page).getByRole('tab', { name: '协作', exact: true }).click()
  await ribbon(page).getByRole('button', { name: '下一处', exact: true }).click()
  await expect(review(page)).toBeHidden()
  await evaluateWorkbench(page, () => { window.__docsReviewListener?.dispose(); delete window.__docsReviewListener })
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.executeWorkbenchUiCommand('doc.operation.open-review'))).toBe(true)
  await expect(review(page)).toBeVisible()
  await evaluateWorkbench(page, ({ studio }) => {
    window.__docsReviewListener = studio.events.addEvent('BeforeCommandExecute', event => {
      if (event.id === 'doc.operation.open-review' && (event.params as { value?: boolean }).value === false) event.cancel = true
    })
  })
  await review(page).getByRole('button', { name: /^(Close|关闭)$/ }).click()
  await expect(review(page)).toBeVisible(); expect(await snapshot(page)).toEqual(before)
  await evaluateWorkbench(page, () => { window.__docsReviewListener?.dispose(); delete window.__docsReviewListener })
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.executeWorkbenchUiCommand('doc.operation.open-review', { value: false }))).toBe(true)
  await expect(review(page)).toBeHidden(); expect(await snapshot(page)).toEqual(before)
})

test('the review operation lock disables Ribbon actions and drawer close until the same owner releases it', async ({ page }) => {
  await seed(page, 'classic')
  await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.executeWorkbenchUiCommand('doc.operation.open-review'))
  await expect(review(page)).toBeVisible()
  await ribbon(page).getByRole('tab', { name: '协作', exact: true }).click()
  await evaluateWorkbench(page, ({ studio }) => {
    window.__docsViewLock = studio.acquireCommandLock(['doc.operation.open-review'], { id: 'review-operation-lock', message: '审阅入口已锁定' }, { unitId: studio.activeDocumentId })
  })
  await expect(ribbon(page).getByRole('button', { name: '下一处', exact: true })).toBeDisabled()
  await expect(review(page).getByRole('button', { name: /^(Close|关闭)$/ })).toBeDisabled()
  await evaluateWorkbench(page, () => { window.__docsViewLock?.dispose(); delete window.__docsViewLock })
  await expect(review(page).getByRole('button', { name: /^(Close|关闭)$/ })).toBeEnabled()
  await review(page).getByRole('button', { name: /^(Close|关闭)$/ }).click()
  await expect(review(page)).toBeHidden()
})

test('review readonly permissions keep the list and previews readable and reject accept/reject operations', async ({ page }) => {
  await seed(page, 'grid')
  await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const document = officeAPI.getActiveDocument()!, model = document.saveModel()
    const readonly = officeAPI.createDocument({ ...model, id: 'review-readonly-ui', permissionRules: [
      { id: 'review-edit-denied', scope: 'document', action: 'edit', effect: 'deny', userIds: [studio.currentUserId] },
    ] })
    const point = { blockId: readonly.getModel().blocks[0]!.id, offset: 0 }
    readonly.setInputSelection({ anchor: point, focus: point })
  })
  const before = await snapshot(page)
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.executeWorkbenchUiCommand('doc.operation.open-review'))).toBe(true)
  await expect(review(page)).toBeVisible()
  expect(await evaluateWorkbench(page, ({ officeAPI }) => {
    try { officeAPI.getActiveDocument()!.executeWorkbenchUiCommand('doc.operation.open-review', { action: 'accept-all' }); return false }
    catch { return true }
  })).toBe(true)
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.executeWorkbenchUiCommand('doc.operation.open-review', { action: 'original' }))).toBe(true)
  const preview = page.getByRole('dialog', { name: '原始版预览', exact: true })
  await expect(preview).toBeVisible()
  await preview.getByRole('button', { name: /^(Close|关闭)$/ }).click()
  await expect(preview).toBeHidden(); await expect(review(page)).toBeVisible()
  expect(await snapshot(page)).toEqual(before)
})

for (const change of ['parameters', 'selection'] as const) {
  test(`a ${change} change during revision-state reading invalidates the deferred Ribbon/Facade action`, async ({ page }) => {
    await seedTrackedReview(page)
    const before = await snapshot(page)
    const accepted = await evaluateWorkbench(page, ({ officeAPI, studio }, change) => {
      const document = officeAPI.getActiveDocument()!, params = { action: change === 'parameters' ? 'accept-all' : 'next' } as const
      let changed = false
      window.__docsReviewListener = studio.events.addEvent('BeforeCommandExecute', event => {
        if (changed || event.id !== 'doc.operation.review-state') return
        changed = true
        if (change === 'parameters') (params as { action: string }).action = 'open'
        else {
          const first = document.getModel().blocks.find(block => block.type === 'paragraph')!
          const point = { blockId: first.id, offset: first.runs.map(run => run.text).join('').length }
          document.setInputSelection({ anchor: point, focus: point })
        }
      })
      return document.executeWorkbenchUiCommand('doc.operation.open-review', params)
    }, change)
    expect(accepted).toBe(true); await expect(review(page)).toBeVisible()
    await expect(review(page).getByRole('listitem').filter({ hasText: 'Tracked review text' })).toHaveCount(1)
    expect(await snapshot(page)).toEqual(before)
    if (change === 'selection') {
      const result = await evaluateWorkbench(page, ({ officeAPI }) => {
        const document = officeAPI.getActiveDocument()!, first = document.getModel().blocks.find(block => block.type === 'paragraph')!
        return { state: document.getInputState(), end: first.runs.map(run => run.text).join('').length }
      })
      expect(result.state?.location.kind).toBe('body')
      if (result.state?.location.kind !== 'body') throw new Error('Expected the retained body selection')
      expect(result.state.location.selection.focus.offset).toBe(result.end)
    }
  })
}

test('an accepted review close cannot steal focus from a newer title input or newer body selection', async ({ page }) => {
  await seed(page, 'grid')
  await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.executeWorkbenchUiCommand('doc.operation.open-review'))
  await expect(review(page)).toBeVisible()
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.executeWorkbenchUiCommand('doc.operation.open-review', { value: false }))).toBe(true)
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const document = officeAPI.getActiveDocument()!, first = document.getModel().blocks.find(block => block.type === 'paragraph')!
    const point = { blockId: first.id, offset: Math.min(1, first.runs.map(run => run.text).join('').length) }
    document.setInputSelection({ anchor: point, focus: point })
  })
  const title = page.getByRole('textbox', { name: '文档名称', exact: true })
  await title.focus(); await expect(review(page)).toBeHidden(); await expect(title).toBeFocused()
})

test('canceling the focus operation also cancels the Footer exit', async ({ page }) => {
  await seed(page, 'grid')
  await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.executeWorkbenchUiCommand('doc.operation.toggle-focus', { value: true }))
  await expect(ribbon(page)).toBeHidden()
  const before = await snapshot(page)
  await evaluateWorkbench(page, ({ studio }) => studio.events.addEvent('BeforeCommandExecute', event => {
    if (event.id === 'doc.operation.toggle-focus') event.cancel = true
  }))
  await page.getByRole('button', { name: '退出专注模式', exact: true }).click()
  await expect(ribbon(page)).toBeHidden()
  await expect(page.getByRole('button', { name: '退出专注模式', exact: true })).toBeVisible()
  expect(await snapshot(page)).toEqual(before)
})

test('a focus command lock disables Footer exit and releasing it restores the same action', async ({ page }) => {
  await seed(page, 'classic')
  await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.executeWorkbenchUiCommand('doc.operation.toggle-focus', { value: true }))
  const before = await snapshot(page), exit = page.getByRole('button', { name: '退出专注模式', exact: true })
  await evaluateWorkbench(page, ({ studio }) => {
    window.__docsViewLock = studio.acquireCommandLock(['doc.operation.toggle-focus'], { id: 'docs-focus-lock', message: '专注模式已锁定' }, { unitId: studio.activeDocumentId })
  })
  await expect(exit).toBeDisabled()
  await evaluateWorkbench(page, () => { window.__docsViewLock?.dispose(); delete window.__docsViewLock })
  await expect(exit).toBeEnabled()
  await exit.click()
  await expect(ribbon(page)).toBeVisible()
  expect(await snapshot(page)).toEqual(before)
})

test('closing the owning document releases its font-resource popup and public callback', async ({ page }) => {
  await seed(page, 'grid')
  await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.executeWorkbenchUiCommand('doc.operation.open-font-assets'))
  await expect(fonts(page)).toBeVisible()
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const document = officeAPI.getActiveDocument()!, saved = document.save(), id = document.id
    officeAPI.disposeUnit(id); officeAPI.createDocument(saved)
  })
  await expect(fonts(page)).toBeHidden()
  await expect(ribbon(page)).toBeVisible()
  expect((await snapshot(page)).undo).toBe(0)
})

test('the Ribbon fullscreen operation uses its actual browser root and can exit without content history', async ({ page }) => {
  await seed(page, 'grid')
  const before = await snapshot(page)
  await ribbon(page).getByRole('tab', { name: '视图', exact: true }).click()
  await ribbon(page).getByRole('button', { name: '全屏', exact: true }).click()
  await expect.poll(() => page.evaluate(() => document.fullscreenElement?.matches('.document-workbench') ?? false)).toBe(true)
  await ribbon(page).getByRole('button', { name: '退出全屏', exact: true }).click()
  await expect.poll(() => page.evaluate(() => document.fullscreenElement === null)).toBe(true)
  expect(await snapshot(page)).toEqual(before)
})

test('paragraph and section sidebars use public operations and the same 300 px settings dock', async ({ page }) => {
  await seed(page, 'grid')
  const before = await snapshot(page)
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!
    .executeWorkbenchUiCommand('sidebar.operation.doc-paragraph-setting-panel'))).toBe(true)
  const paragraph = page.locator('[data-document-paragraph-settings]')
  await expect(paragraph).toBeVisible()
  const lineSpacing = paragraph.getByRole('spinbutton', { name: '行距 (×)', exact: true })
  await expect(lineSpacing).toHaveAttribute('aria-valuemin', '1')
  await expect(lineSpacing).toHaveAttribute('aria-valuemax', '5')
  await paragraph.getByRole('combobox', { name: '行距规则', exact: true }).click()
  await page.getByRole('option', { name: '固定值', exact: true }).click()
  await expect(paragraph.getByRole('spinbutton', { name: '行距 (px)', exact: true })).toHaveAttribute('aria-valuemax', '100')
  const formatted = await snapshot(page)
  expect(formatted.undo).toBe(before.undo + 1)
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!
    .executeWorkbenchUiCommand('sidebar.operation.doc-section-setting-panel'))).toBe(true)
  await expect(paragraph).toBeHidden()
  await expect(page.locator('.document-settings-dock').filter({ hasText: '分节设置' })).toBeVisible()
  expect(await snapshot(page)).toEqual(formatted)
})

test('canonical and legacy page-setting operations open one dialog and share cancellation/locks', async ({ page }) => {
  await seed(page, 'grid')
  const before = await snapshot(page), dialog = page.getByRole('dialog', { name: '页面设置', exact: true })
  for (const id of ['docs.operation.open-page-setting', 'doc.operation.open-page-settings'] as const) {
    expect(await evaluateWorkbench(page, ({ officeAPI }, id) => officeAPI.getActiveDocument()!.executeWorkbenchUiCommand(id), id)).toBe(true)
    await expect(dialog).toBeVisible()
    await dialog.getByRole('button', { name: /^取\s*消$/ }).click()
    await expect(dialog).toBeHidden()
  }
  await evaluateWorkbench(page, ({ studio }) => {
    window.__docsViewLock = studio.acquireCommandLock(['doc.operation.open-page-settings'], { id: 'page-setting-alias-lock', message: '页面设置已锁定' }, { unitId: studio.activeDocumentId })
  })
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!
    .executeWorkbenchUiCommand('docs.operation.open-page-setting'))).toBe(false)
  await expect(dialog).toBeHidden()
  expect(await snapshot(page)).toEqual(before)
})
