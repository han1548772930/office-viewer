import { fileURLToPath } from 'node:url'
import { test, expect } from '@playwright/test'

const fixture = fileURLToPath(new URL('../../packages/office-studio/tests/fixtures/sheet-selection-input.html', import.meta.url))
test('a main-pane freeze guide can be canceled or moved without changing the other axis', async ({ page }) => {
  await page.goto('/@fs/' + fixture.replaceAll('\\', '/'))
  const grid = page.getByRole('grid', { name: '工作表画布', exact: true })
  await expect(grid).toBeVisible()
  await page.evaluate(() => window.selectionInputFixture.seed({ freeze: { rows: 2, columns: 1 } }))
  const rect = row => page.evaluate(row => window.selectionInputFixture.rect(row, 3, false), row)
  const freeze = () => page.evaluate(() => {
    const sheet = window.selectionInputFixture.snapshot().sheets[0]
    return [sheet.frozenRows, sheet.frozenCols]
  })
  const begin = async () => {
    const from = await rect(1), to = await rect(4)
    await page.mouse.move(from.x + from.width / 2, from.y + from.height - 1)
    await expect(grid).toHaveCSS('cursor', 'grab')
    await page.mouse.down()
    await page.mouse.move(to.x + to.width / 2, to.y, { steps: 5 })
    await expect(grid).toHaveCSS('cursor', 'grabbing')
  }
  await begin(); await page.keyboard.press('Escape'); await page.mouse.up()
  expect(await freeze()).toEqual([2, 1])
  await begin(); await page.mouse.up()
  await expect.poll(freeze).toEqual([4, 1])
  await grid.press('Control+z'); await expect.poll(freeze).toEqual([2, 1])
})
