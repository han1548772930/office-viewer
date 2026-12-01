import { expect } from '@playwright/test'

export async function chooseAntSelect(page, input, label) {
  if (await input.getAttribute('aria-expanded') !== 'true') await input.click()
  await expect(input).toHaveAttribute('aria-expanded', 'true')
  const listId = await input.getAttribute('aria-controls')
  if (!listId) throw new Error('The Ant Select input has no controlled list')
  const popup = page.locator('.ant-select-dropdown').filter({ has: page.locator(`[id="${listId}"]`) })
  const matcher = label instanceof RegExp ? label : new RegExp(`^${label.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}$`)
  const option = popup.locator('.ant-select-item-option-content').filter({ hasText: matcher })
  // The bounded keyboard walk uses the real virtual-list scroll contract before clicking the option.
  for (let step = 0; !await option.count() && step < 100; step++) await input.press('ArrowDown')
  await option.click()
  const multiple = await input.evaluate(node => node.closest('.ant-select')?.classList.contains('ant-select-multiple'))
  if (!multiple) await expect(popup).not.toBeVisible()
}
